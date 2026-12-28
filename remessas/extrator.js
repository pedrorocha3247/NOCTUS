/**
 * Remessas — leitura do texto do PDF.
 *
 * O conferencia.app lê o PDF com PyMuPDF: page.get_text("text", sort=True). Aqui é usado o MESMO motor (MuPDF, na versão
 * compilada para o navegador) e a mesma montagem das linhas: junta letras em palavras, palavras em linhas e transforma a
 * distância entre elas em espaços. Isso importa porque as regras de extração das parcelas dependem desses espaços.
 *
 * O arquivo é lido no computador de quem usa: nada é enviado para servidor.
 */
import { arredondar } from "./python.js";

const TOLERANCIA = 3;
const EPS = 1e-5;
const OPCOES = "preserve-ligatures,preserve-whitespace,clip,use-cid-for-unknown-unicode";

const vazio = (r) => r[0] >= r[2] || r[1] >= r[3];
const invalido = (r) => r[0] > r[2] || r[1] > r[3];
const NADA = () => [2147483520, 2147483520, -2147483648, -2147483648];
/** união do MuPDF (ignora retângulo inválido) */
const unir = (a, b) => (invalido(b) ? a : invalido(a) ? b
  : [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])]);
/** união do PyMuPDF (ignora retângulo vazio) */
const incluir = (a, b) => (vazio(b) ? a : vazio(a) ? b
  : [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])]);
const tocam = (a, b) => !(a[0] >= b[2] || a[1] >= b[3] || a[2] <= b[0] || a[3] <= b[1]);
const separa = (c) => c <= 32 || c === 160 || (c >= 0x202a && c <= 0x202e);
const direitaEsquerda = (c) => c >= 0x590 && c <= 0x900;

const caixaDoQuad = (q) => [Math.min(q[0], q[2], q[4], q[6]), Math.min(q[1], q[3], q[5], q[7]),
  Math.max(q[0], q[2], q[4], q[6]), Math.max(q[1], q[3], q[5], q[7])];

/** Retângulo da letra. Fonte com altura menor que 1 é corrigida como o PyMuPDF faz (JM_char_quad). */
function caixaDaLetra(quad, origem, tam, dir, vertical, letra, fonte) {
  if (vertical) {
    const r = caixaDoQuad(quad);
    if (r[3] < r[1] + tam) r[1] = r[3] - tam;
    return r;
  }
  const [c, s] = dir;
  // cantos em relação à origem da letra, com a linha "deitada"
  const p = [];
  for (let i = 0; i < 8; i += 2) {
    const x = quad[i] - origem[0], y = quad[i + 1] - origem[1];
    p.push([x * c + y * s, -x * s + y * c]);
  }
  let asc = -p[0][1] / tam, desc = -p[2][1] / tam;
  let soma = asc - desc + EPS;
  if (soma >= 1 - 1e-6) return caixaDoQuad(quad);
  if (asc < 1e-3) { desc = -0.1; asc = 0.9; soma = 1; }
  desc /= soma; asc /= soma;
  const alt = asc - desc;
  asc = (asc * tam) / alt; desc = (desc * tam) / alt;
  p[0][1] = p[1][1] = -asc; p[2][1] = p[3][1] = -desc;
  if (p[2][0] < 0) { p[2][0] = 0; p[0][0] = 0; }
  if (p[3][0] - p[2][0] < EPS) {
    const g = fonte.encodeCharacter(letra);
    if (g) { p[3][0] = p[2][0] + fonte.advanceGlyph(g, 0) * tam; p[1][0] = p[3][0]; }
  }
  return caixaDoQuad(p.flatMap(([x, y]) => [x * c - y * s + origem[0], x * s + y * c + origem[1]]));
}

/** Palavras da página: [x0, y0, x1, y1, texto] */
function palavrasDaPagina(stext, limite) {
  const palavras = [];
  let texto = "", caixa = NADA(), ultimaRtl = false, vertical = false, dir = [1, 0];
  const fechar = () => {
    if (!vazio(caixa)) { palavras.push([...caixa, texto]); caixa = NADA(); }
  };
  stext.walk({
    beginLine(_, modo, d) { texto = ""; vertical = !!modo; dir = d; },
    onChar(ch, origem, fonte, tam, quad) {
      const cod = ch.codePointAt(0);
      const r = caixaDaLetra(quad, origem, tam, dir, vertical, cod, fonte);
      if (!tocam(limite, r)) return;
      const sep = separa(cod), rtl = direitaEsquerda(cod);
      if (sep || rtl !== ultimaRtl) {
        if (!texto && sep) return;
        fechar();
        texto = "";
        if (sep) return;
      }
      texto += ch; ultimaRtl = rtl;
      caixa = unir(caixa, r);
    },
    endLine() { if (texto) fechar(); texto = ""; },
  });
  return palavras;
}

const mesmaLinha = (a, b) => Math.abs(a[1] - b[1]) <= TOLERANCIA || Math.abs(a[3] - b[3]) <= TOLERANCIA;

function ordenarPalavras(ps) {
  ps.sort((a, b) => a[3] - b[3] || a[0] - b[0]);
  const saida = [];
  let linha = [ps[0]], caixa = ps[0].slice(0, 4);
  const soltar = () => { linha.sort((a, b) => a[0] - b[0]); saida.push(...linha); };
  for (const p of ps.slice(1)) {
    if (mesmaLinha(p, caixa)) { linha.push(p); caixa = incluir(caixa, p.slice(0, 4)); }
    else { soltar(); linha = [p]; caixa = p.slice(0, 4); }
  }
  soltar();
  return saida;
}

function textoDaPagina(palavras) {
  if (!palavras.length) return "";
  const ps = ordenarPalavras(palavras);
  const margem = ps.reduce((c, p) => incluir(c, p.slice(0, 4)), NADA())[0];
  const montar = (linha) => {
    linha.sort((a, b) => a[0] - b[0]);
    let t = "", x1 = margem;
    for (const p of linha) {
      const n = Math.max(arredondar(((p[0] - x1) / (p[2] - p[0])) * [...p[4]].length), x1 === margem || p[0] <= x1 ? 0 : 1);
      t += " ".repeat(Math.max(0, n)) + p[4];
      x1 = p[2];
    }
    return t;
  };
  const linhas = [];
  let linha = [ps[0]], caixa = ps[0].slice(0, 4);
  for (const p of ps.slice(1)) {
    if (mesmaLinha(caixa, p)) { linha.push(p); caixa = incluir(caixa, p.slice(0, 4)); }
    else { linhas.push([caixa, montar(linha)]); linha = [p]; caixa = p.slice(0, 4); }
  }
  linhas.push([caixa, montar(linha)]);
  linhas.sort((a, b) => a[0][3] - b[0][3]);
  let texto = linhas[0][1], y1 = linhas[0][0][3];
  for (const [c, t] of linhas.slice(1)) {
    const n = Math.min(arredondar((c[1] - y1) / (c[3] - c[1])), 5);
    texto += "\n".repeat(Math.max(0, n + 1)) + t;
    y1 = c[3];
  }
  return texto;
}

const TRACOS = /[\u2010\u2011\u2012\u2013\u2014\u2015\u2212]/g;
export const normalizarTexto = (s) =>
  s.replace(TRACOS, "-").replace(/\u00a0/g, " ").replace(/[\u200b\u200c\u200d\ufeff]/g, "").normalize("NFKC");

/** Texto do PDF inteiro. Devolve "" quando não dá para ler (corrompido, com senha, só imagem). `mupdf` = módulo já carregado. */
export function extrairTexto(mupdf, bytes, aoErrar = () => {}) {
  let doc = null;
  try {
    doc = mupdf.Document.openDocument(bytes, "application/pdf");
    if (doc.needsPassword()) return "";
    let texto = "";
    for (let i = 0, n = doc.countPages(); i < n; i++) {
      const pagina = doc.loadPage(i);
      const obj = pagina.getObject?.();
      if (obj && obj.getInheritable("Rotate").asNumber()) obj.put("Rotate", 0);   // o PyMuPDF lê a página sem a rotação
      const lista = pagina.toDisplayList(true);
      const st = lista.toStructuredText(OPCOES);
      texto += textoDaPagina(palavrasDaPagina(st, pagina.getBounds())) + "\n";
      st.destroy(); lista.destroy(); pagina.destroy();
    }
    return normalizarTexto(texto);
  } catch (e) {
    aoErrar(e);
    return "";
  } finally { try { doc?.destroy(); } catch { /* já liberado */ } }
}
