/**
 * Conversão de Arquivos — Telegramas: .txt ou planilha do SMT/SAC → .csv dos Correios (migrado do conferencia.app, 28/12/2026).
 *
 * O formato de saída (separador ;, 24 colunas, CRLF, windows-1252) é o aceito pelos Correios: não mudar.
 * Só regras (sem tela, sem rede). Os arquivos são lidos no computador de quem usa.
 */
import { strip, splitlines, textoNumero, ordem } from "../remessas/python.js";

const PASTA_SAIDA = "_SAIDA";
const ABA_DADOS = "INSIRA OS DADOS";
const N_CADASTRO = 18, N_COLUNAS = 27, COL_NOME = 2;

/** CEPs que os Correios recusam → CEP aceito. */
const CEPS_CORRIGIDOS = { "19274000": "19272338", "18681830": "18681608", "81320000": "81320490", "14955000": "14955154",
  "00001000": "04718000", "13295000": "13295001", "18185000": "18185001", "18725000": "18725001", "06730000": "06733402" };
const UFS = new Set(("AC AL AP AM BA CE DF ES GO MA MT MS MG PA PB PR PE PI RJ RN RS RO RR SC SP SE TO").split(" "));

/* ------------------------------------------------------------ windows-1252 */
const ALTOS = "€\ufffd‚ƒ„…†‡ˆ‰Š‹Œ\ufffdŽ\ufffd\ufffd‘’“”•–—˜™š›œ\ufffdžŸ";
export function deCp1252(bytes) {
  let s = "";
  for (const b of bytes) s += b >= 0x80 && b <= 0x9f ? ALTOS[b - 0x80] : String.fromCharCode(b);
  return s;
}
/** Letra que não existe no windows-1252 vira "?" (como no original). `perdidas` conta quantas. */
function paraCp1252(texto, conta) {
  const out = [];
  for (const ch of texto) {
    const c = ch.codePointAt(0);
    if (c < 0x80 || (c >= 0xa0 && c <= 0xff)) { out.push(c); continue; }
    const i = ch === "\ufffd" ? -1 : ALTOS.indexOf(ch);
    if (i >= 0) out.push(0x80 + i); else { out.push(63); conta.perdidas++; }
  }
  return new Uint8Array(out);
}

/* ------------------------------------------------------------ uma linha do .txt → 24 campos */
function ajustarCep(cep) {
  const c = [...cep].filter((x) => /[\p{Nd}²³¹]/u.test(x)).join("").padStart(8, "0");
  return c === "00000000" ? "" : CEPS_CORRIGIDOS[c] || c;
}
const limpar = (v, virgula = true) => { const t = v.replaceAll(";", ""); return virgula ? t.replaceAll(",", "") : t; };
function expandirData(v) {
  const t = strip(v), p = t.split("/");
  return p.length === 3 && /^\d{2}$/.test(p[2]) ? `${p[0]}/${p[1]}/20${p[2]}` : t;
}
function camposDaLinha(linha) {
  const p = linha.split("#"), c = (i) => p[i] ?? "";
  const nome = limpar(c(2));
  if (!strip(nome)) return null;
  const a1 = limpar(c(19));
  return [".", nome, "", limpar(c(14)), limpar(c(15)), "", ajustarCep(c(9)), "", limpar(c(3)), limpar(c(4)), limpar(c(7)), limpar(c(8)),
    "N", limpar(c(5)), limpar(c(6)),
    "Auxiliar1:" + (a1.startsWith("À ") ? "A " + a1.slice(2) : a1), "Auxiliar2:" + expandirData(limpar(c(20))),
    "Auxiliar3:" + limpar(c(21)), "Auxiliar4:" + limpar(c(22)), "Auxiliar5:" + limpar(c(23), false),
    "Auxiliar6:" + limpar(c(24)).replaceAll("(", "").replaceAll(")", " "),
    "Auxiliar7:" + limpar(c(25)), "Auxiliar8:" + limpar(c(26)), "Auxiliar9:" + limpar(c(27))];
}
const registrosDoTexto = (t) => splitlines(t).filter((l) => strip(l)).map(camposDaLinha).filter(Boolean);
/** UF vazia ou fora do Brasil, ou CEP começando com 00. Endereço estrangeiro com UF brasileira não é detectado. */
const internacional = (c) => !UFS.has(strip(c[11]).toUpperCase()) || c[6].startsWith("00");

function ordenarENumerar(rs) {
  rs.sort((a, b) => ordem(a[6], b[6]));
  const n = new Map();
  for (const c of rs) {
    const nome = c[1], q = (n.get(nome) || 0) + 1;
    n.set(nome, q);
    if (q > 1) c[1] = `(${q}) ${nome}`;
  }
  return rs;
}

/** modelos: Map(nome → [textos]) */
export function converterTextos(modelos) {
  const arquivos = [], resumo = [], conta = { perdidas: 0 };
  let nac = 0, int = 0;
  const csv = (rs) => paraCp1252(rs.map((c) => c.join(";") + "\r\n").join(""), conta);
  for (const modelo of [...modelos.keys()].sort(ordem)) {
    const rs = modelos.get(modelo).flatMap(registrosDoTexto);
    if (!rs.length) continue;
    const fora = ordenarENumerar(rs.filter(internacional));
    const aqui = ordenarENumerar(rs.filter((c) => !fora.includes(c)));
    arquivos.push([`${modelo}.csv`, csv(aqui)]);
    if (fora.length) arquivos.push([`${modelo}_INTERNACIONAL.csv`, csv(fora)]);
    nac += aqui.length; int += fora.length;
    resumo.push({ modelo, arquivo: `${modelo}.csv`, nacionais: aqui.length, internacionais: fora.length,
                  arquivoInternacional: fora.length ? `${modelo}_INTERNACIONAL.csv` : null });
  }
  return { arquivos, modelos: resumo, nacionais: nac, internacionais: int, letrasPerdidas: conta.perdidas };
}

/* ------------------------------------------------------------ nomes dos modelos (vêm das pastas) */
const partes = (r) => String(r || "").replaceAll("\\", "/").split("/").filter((p) => p && p !== ".");
const semExt = (n) => { const i = n.lastIndexOf("."); return i > 0 ? n.slice(0, i) : n; };
export function modeloDoTxt(rel) {
  const p = partes(rel);
  if (!p.length || p.includes(PASTA_SAIDA)) return null;
  return p.length >= 2 ? p[p.length - 2] : semExt(p[0]);
}
export function modeloDaPlanilha(rel) {
  const p = partes(rel);
  if (!p.length) return null;
  return p.length >= 2 && p[p.length - 2] !== PASTA_SAIDA ? p[p.length - 2] : semExt(p[p.length - 1]);
}
export const nomeBase = (rel) => partes(rel)[0] || null;
export const ehPlanilha = (n) => /\.xlsx?$/i.test(n);
export const ehTxt = (n) => /\.txt$/i.test(n);

/* ------------------------------------------------------------ planilha do SMT/SAC → mesmo texto do .txt */
class Aviso extends Error { constructor(m) { super(m); this.aviso = true; } }
export { Aviso };
const p2 = (n) => String(n).padStart(2, "0");

/**
 * `conta.quebradas`: células com # ou quebra de linha, que desalinham os campos do registro.
 * `conta.datas`: datas de planilha .xlsx, que saem como "2026-05-28 00:00:00" (no .xls saem dd/mm/aaaa). É assim no original.
 */
export function textoDaPlanilha(XLSX, bytes, nome, conta = { quebradas: 0, datas: 0 }) {
  const wb = XLSX.read(bytes, { type: "array", cellNF: true, cellText: false, sheets: ABA_DADOS });
  const xlsx = /\.xlsx$/i.test(nome);
  if (!wb.SheetNames.includes(ABA_DADOS)) {
    throw new Aviso(`A planilha não tem a aba "${ABA_DADOS}". Abas encontradas: ${wb.SheetNames.join(", ")}.`);
  }
  const ws = wb.Sheets[ABA_DADOS], linhas = [];
  if (!ws["!ref"]) return "";
  const base1904 = !!wb.Workbook?.WBProps?.date1904;
  const valor = (cel) => {
    if (!cel || cel.t === "z" || cel.v === undefined) return "";
    if (cel.t === "b") return xlsx ? (cel.v ? "True" : "False") : cel.v ? "1" : "0";
    if (cel.t === "e") return xlsx ? String(cel.w ?? "") : String(cel.v);
    if (cel.t === "n") {
      if (cel.z && XLSX.SSF.is_date(cel.z)) {
        const d = XLSX.SSF.parse_date_code(cel.v, { date1904: base1904 });
        if (d && xlsx) conta.datas++;
        if (d) return xlsx ? `${d.y}-${p2(d.m)}-${p2(d.d)} ${p2(d.H)}:${p2(d.M)}:${p2(Math.floor(d.S))}` : `${p2(d.d)}/${p2(d.m)}/${d.y}`;
      }
      return textoNumero(cel.v, false);
    }
    return strip(cel.v);
  };
  for (let r = 1, fim = XLSX.utils.decode_range(ws["!ref"]).e.r; r <= fim; r++) {
    const campos = Array.from({ length: N_COLUNAS }, (_, c) => valor(ws[XLSX.utils.encode_cell({ r, c })]));
    if (!strip(campos[COL_NOME])) continue;
    conta.quebradas += campos.filter((x) => /[#\n\r]/.test(x)).length;
    // 18 de cadastro + 1 campo VAZIO FIXO + 9 auxiliares: sem o vazio, os auxiliares saem deslocados
    linhas.push([...campos.slice(0, N_CADASTRO), "", ...campos.slice(N_CADASTRO)].join("#") + "#");
  }
  return linhas.join("\n");
}

/* ------------------------------------------------------------ .zip */
const CP437 = "ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜ¢£¥₧ƒáíóúñÑªº¿⌐¬½¼¡«»░▒▓│┤╡╢╖╕╣║╗╝╜╛┐└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀αßΓπΣσµτΦΘΩδ∞φε∩≡±≥≤⌠⌡÷≈°∙·√ⁿ²■\u00a0";
const nomeZip = (b) => (typeof b === "string" ? b : [...b].map((x) => (x < 128 ? String.fromCharCode(x) : CP437[x - 128])).join(""));

/** itens: [{ rel, bytes }] → { modelos, base } */
export function coletar({ XLSX }, itens, base, conta) {
  const modelos = new Map();
  for (const { rel, bytes } of itens) {
    const plan = ehPlanilha(rel);
    if (!plan && !ehTxt(rel)) continue;
    const modelo = plan ? modeloDaPlanilha(rel) : modeloDoTxt(rel);
    if (!modelo) continue;
    base ??= nomeBase(rel);
    if (!modelos.has(modelo)) modelos.set(modelo, []);
    modelos.get(modelo).push(plan ? textoDaPlanilha(XLSX, bytes, rel, conta) : deCp1252(bytes));
  }
  return { modelos, base };
}
export async function abrirZip(JSZip, bytes) {
  let z;
  try { z = await JSZip.loadAsync(bytes, { decodeFileName: nomeZip }); }
  catch { throw new Aviso("O arquivo enviado não é um .zip válido."); }
  const itens = [];
  for (const f of Object.values(z.files)) {
    if (!f.dir && (ehTxt(f.name) || ehPlanilha(f.name))) itens.push({ rel: f.unsafeOriginalName || f.name, bytes: await f.async("uint8array") });
  }
  return itens;
}

/**
 * tipo: "pasta" (itens com caminho relativo), "zip" ou "planilha" (um arquivo só).
 * Devolve o resultado de converterTextos + { zip, nomeZip, quebradas, datas }.
 */
export async function converterEnvio({ XLSX, JSZip }, tipo, itens) {
  const conta = { quebradas: 0, datas: 0 };
  let r;
  if (tipo === "zip") r = coletar({ XLSX }, await abrirZip(JSZip, itens[0].bytes), semExt(partes(itens[0].rel).pop()), conta);
  else if (tipo === "planilha") {
    const { rel, bytes } = itens[0];
    r = { modelos: new Map([[modeloDaPlanilha(rel), [textoDaPlanilha(XLSX, bytes, rel, conta)]]]), base: semExt(partes(rel).pop()) };
  } else r = coletar({ XLSX }, itens, null, conta);
  if (!r.modelos.size) throw new Aviso("Não encontrei .txt nem planilha válida.");
  const res = converterTextos(r.modelos);
  if (!res.arquivos.length) throw new Aviso("Nenhum registro válido encontrado.");
  const z = new JSZip();
  for (const [n, b] of res.arquivos) z.file(n, b);
  return { ...res, ...conta, nomeZip: `${r.base || "saida"}.zip`, zip: await z.generateAsync({ type: "uint8array", compression: "DEFLATE" }) };
}
