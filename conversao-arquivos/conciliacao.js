/**
 * Conversão de Arquivos — Conciliação: relatório RELRegistroConc (Crystal Reports) → 7 colunas
 * Data | RLC | Lin | Contra Partida | Histórico | Débito | Crédito (migrado do conferencia.app, 28/12/2026).
 * Cada linha é reconhecida pelo CONTEÚDO, não pela posição. Só regras (sem tela, sem rede).
 */
import { strip, textoNumero } from "../remessas/python.js";
import { Aviso } from "./correios.js";

const C = { data: 1, rlc: 3, lin: 5, cp: 14, extra: 15, hist: 16, deb: 26, cred: 29, totais: 23, resRotulo: 8, resValor: 21, resTitulo: 13 };
const CABECALHO = ["Data", "RLC", "Lin", "Contra Partida", "Histórico", "Débito", "Crédito"];
const VAZIA = () => ["", "", "", "", "", "", ""];
const nada = (v) => v === "" || v === null || v === undefined;

/** 1ª aba como grade de valores crus. No .xlsx, célula com formato de data já vem como data. */
function lerGrade(XLSX, bytes, nome) {
  const wb = XLSX.read(bytes, { type: "array", cellNF: true, cellText: false, sheets: 0 });
  const ws = wb.Sheets[wb.SheetNames[0]], xls = !/\.xlsx$/i.test(nome);
  const base1904 = !!wb.Workbook?.WBProps?.date1904;
  // serial do Excel → data em UTC (o ExcelJS grava em UTC, então o dia não muda com o fuso)
  const paraData = (n) => new Date(Math.round((n - 25569 + (base1904 ? 1462 : n < 60 ? 1 : 0)) * 86400) * 1000);
  const grade = [];
  if (!ws?.["!ref"]) return { grade, xls, paraData };
  const fim = XLSX.utils.decode_range(ws["!ref"]).e;
  for (let r = 0; r <= fim.r; r++) {
    const l = [];
    for (let c = 0; c <= Math.max(fim.c, 32); c++) {
      const cel = ws[XLSX.utils.encode_cell({ r, c })];
      if (!cel || cel.t === "z" || cel.v === undefined) l.push("");
      else if (!xls && cel.t === "n" && cel.z && XLSX.SSF.is_date(cel.z)) l.push(paraData(cel.v));
      else l.push(cel.v);
    }
    grade.push(l);
  }
  return { grade, xls, paraData };
}

/** '1.234,56' → 1234.56 */
function numero(v) {
  if (nada(v)) return null;
  if (typeof v === "number") return v;
  let s = strip(v);
  const neg = s.endsWith("-") || s.startsWith("-");
  s = strip(s.replace(/^-+|-+$/g, "").replaceAll(".", "").replaceAll(",", "."));
  if (!/^\+?(\d+\.?\d*|\.\d+)$/.test(s)) return null;
  return neg ? -Number(s) : Number(s);
}

export function organizar(XLSX, bytes, nome) {
  const { grade, xls, paraData } = lerGrade(XLSX, bytes, nome);
  const txt = (v) => (nada(v) ? "" : typeof v === "number" ? textoNumero(v, xls) : strip(v));
  const linhas = [], secoes = [];
  let viuResumo = false;
  const por = (tipo, cels) => linhas.push([tipo, cels]);
  for (const l of grade) {
    const c1 = l[C.data];
    if (typeof c1 === "number" || c1 instanceof Date) {
      por("dado", [xls && typeof c1 === "number" ? paraData(c1) : c1, txt(l[C.rlc]), nada(l[C.lin]) ? "" : l[C.lin],
        nada(l[C.cp]) ? "" : l[C.cp], txt(l[C.hist]), numero(l[C.deb]), numero(l[C.cred])]);
      if (secoes.length) secoes[secoes.length - 1].qtde++;
      continue;
    }
    const s1 = typeof c1 === "string" ? strip(c1) : "";
    if (s1.startsWith("Lançamentos")) {
      por("secao", [s1, "", "", "", "", "", ""]);
      if (!secoes.length) por("vazia", VAZIA());
      por("header", [...CABECALHO]);
      secoes.push({ nome: s1, qtde: 0 });
      continue;
    }
    if (c1 === "Data" && l[C.rlc] === "RLC") continue;
    const rotulo = typeof c1 === "string" ? strip(c1.split(":")[0]) : "";
    if (["Conta", "Data", "Status"].includes(rotulo)) {
      por("cab", [s1, "", "", "", txt(l[C.extra]), "", ""]);
      if (rotulo === "Status") { por("vazia", VAZIA()); por("vazia", VAZIA()); }
      continue;
    }
    if (txt(l[C.totais]).includes("Totais")) { por("totais", ["", "", "", "", "Totais =>", numero(l[C.deb]), numero(l[C.cred])]); continue; }
    if (txt(l[C.resTitulo]) === "Resumo da Conciliação") { por("resumo_tit", ["", "", "", "", "Resumo da Conciliação", "", ""]); viuResumo = true; continue; }
    if (viuResumo && txt(l[C.resRotulo]) && !nada(l[C.resValor])) por("resumo", ["", "", "", "", txt(l[C.resRotulo]), numero(l[C.resValor]), ""]);
  }
  return { linhas, secoes };
}

function nomeSaida(linhas) {
  for (const [tipo, cels] of linhas) {
    const m = tipo === "cab" && cels[0].startsWith("Data") && /(\d{2})\/(\d{2})\/(\d{4})/.exec(cels[0]);
    if (m) return `Conciliação_${m[2]}.${m[3]}.xlsx`;
  }
  return "Conciliação.xlsx";
}

export async function converterConciliacao({ XLSX, ExcelJS }, bytes, nome) {
  const { linhas, secoes } = organizar(XLSX, bytes, nome);
  const total = linhas.filter(([t]) => t === "dado").length;
  if (!total) throw new Aviso("Nenhum lançamento encontrado. Confira se a planilha é o relatório de Conciliação original.");
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Conciliação", { views: [{ showGridLines: false }] });
  linhas.forEach(([tipo, cels], i) => {
    const r = ws.getRow(i + 1);
    r.height = 13;
    cels.forEach((v, j) => {
      if (nada(v)) return;
      const c = r.getCell(j + 1), valor = j >= 5 && typeof v === "number";
      c.value = v;
      c.font = { name: "Arial", size: 10, ...(["secao", "header", "totais", "resumo_tit"].includes(tipo) ? { bold: true } : {}) };
      c.alignment = { vertical: "middle", ...(valor ? { horizontal: "right" } : {}) };
      if (valor) c.numFmt = "#,##0.00";
      if (j === 0 && v instanceof Date) c.numFmt = "DD/MM/YYYY";
    });
  });
  for (let c = 1; c <= 7; c++) ws.getColumn(c).width = 7;
  return { secoes, total, nome: nomeSaida(linhas), bytes: new Uint8Array(await wb.xlsx.writeBuffer()),
           tipo: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" };
}
