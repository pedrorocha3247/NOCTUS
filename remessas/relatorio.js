/**
 * Remessas — relatórios em Excel (mesmas abas, colunas, nomes e formatos do conferencia.app).
 * Recebe o ExcelJS e o JSZip já carregados. Devolve { nome, bytes, tipo }.
 */
import { textoNumero, ordem } from "./python.js";
import { tabela } from "./regras.js";

const XLSX_TIPO = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const INTEIRAS = ["LOTES", "QtdParc_Alvo"];
const slug = (nome) => {
  const b = String(nome).split("/").pop(), p = b.lastIndexOf(".");
  return (p > 0 ? b.slice(0, p) : b).replace(/[^A-Za-z0-9_-]+/g, "_").slice(0, 40) || "arquivo";
};
function nomeAba(bruto, usados) {
  let limpo = String(bruto).replace(/[:\\/?*[\]]/g, "_").slice(0, 31) || "Aba";
  const base = limpo;
  for (let n = 2; usados.has(limpo); n++) limpo = base.slice(0, 31 - `_${n}`.length) + `_${n}`;
  usados.add(limpo);
  return limpo;
}
const carimbo = (d) => {
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
};

/** abas: [[nome, tabela], ...] → bytes do .xlsx */
async function planilha(ExcelJS, abas) {
  const wb = new ExcelJS.Workbook();
  const fina = { style: "thin" };
  for (const [nome, t] of abas) {
    const ws = wb.addWorksheet(nome, { views: [{ showGridLines: false }] });
    if (!t.colunas.length) continue;
    const topo = ws.addRow(t.colunas);
    topo.eachCell({ includeEmpty: true }, (c) => {
      c.font = { bold: true }; c.alignment = { horizontal: "center", vertical: "top" };
      c.border = { top: fina, left: fina, bottom: fina, right: fina };
    });
    const larg = t.colunas.map((c) => c.length);
    for (const l of t.linhas) {
      const vals = t.colunas.map((c) => l[c] ?? null);
      const r = ws.addRow(vals);
      vals.forEach((v, i) => {
        if (typeof v === "number") {
          r.getCell(i + 1).numFmt = nome === "Resumo" && i === 1 ? "0" : "#,##0.00";
          if (v) larg[i] = Math.max(larg[i], textoNumero(v, !INTEIRAS.includes(t.colunas[i])).length);
        } else if (v) larg[i] = Math.max(larg[i], [...v].length);
      });
    }
    larg.forEach((n, i) => { ws.getColumn(i + 1).width = Math.min(Math.max((n + 2) * 1.15, 10), 60); });
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: t.linhas.length + 1, column: t.colunas.length } };
  }
  return new Uint8Array(await wb.xlsx.writeBuffer());
}
async function compactar(JSZip, arquivos) {
  const z = new JSZip();
  const usados = new Set();
  for (const [nome, bytes] of arquivos) {
    // dois PDFs com nome parecido não podem se sobrescrever dentro do .zip (no original, um dos relatórios se perdia)
    let n = nome;
    for (let i = 2; usados.has(n); i++) n = nome.replace(/\.xlsx$/, `_${i}.xlsx`);
    usados.add(n); z.file(n, bytes);
  }
  return z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
const porEmpreendimento = (t) => {
  const g = new Map();
  for (const l of t.linhas) { if (!g.has(l.Empreendimento)) g.set(l.Empreendimento, []); g.get(l.Empreendimento).push(l); }
  return [...g].sort(([a], [b]) => ordem(a, b)).map(([e, ls]) => [e, tabela(ls, t.colunas)]);
};
const excel = (nome, bytes) => ({ nome, bytes, tipo: XLSX_TIPO });

export async function relatorioValidacao({ ExcelJS, JSZip }, r, formato, agora = new Date()) {
  const q = carimbo(agora);
  if (formato === "zip") {
    const arqs = [];
    for (const a of r.porArquivo) arqs.push([`relatorio_${r.modo}_${slug(a.nome)}.xlsx`, await planilha(ExcelJS,
      [["Divergencias", a.divergencias], ["Cobertura_Analise", a.cobertura], ["Todas_Parcelas_Extraidas", a.todas]])]);
    return { nome: `relatorios_${r.modo}_${q}.zip`, bytes: await compactar(JSZip, arqs), tipo: "application/zip" };
  }
  const fixas = [["Cobertura_Analise", r.cobertura], ["Todas_Parcelas_Extraidas", r.todas]];
  const usados = new Set(fixas.map(([n]) => n));
  const div = formato === "por_emp" && r.divergencias.linhas.length
    ? porEmpreendimento(r.divergencias).map(([e, t]) => [nomeAba(`Div_${e}`, usados), t]) : [["Divergencias", r.divergencias]];
  const miolo = r.porArquivo.length === 1 ? slug(r.porArquivo[0].nome) : `${r.porArquivo.length}_arquivos`;
  return excel(`relatorio_${r.modo}_${miolo}_${q}.xlsx`, await planilha(ExcelJS, [...div, ...fixas]));
}

export async function relatorioComparacao({ ExcelJS, JSZip }, r, formato, agora = new Date()) {
  const q = carimbo(agora);
  const completas = (f) => [["Resumo", r.resumo], ["Lotes Adicionados", f(r.adicionados)], ["Lotes Removidos", f(r.removidos)],
    ["Divergências de Valor", f(r.divergencias)], ["Parcelas Novas por Lote", f(r.parcelasNovas)],
    ["Parcelas Removidas por Lote", f(r.parcelasRemovidas)]];
  const detalhes = [["Div", r.divergencias], ["Add", r.adicionados], ["Rem", r.removidos], ["ParcNovas", r.parcelasNovas],
    ["ParcRem", r.parcelasRemovidas]];
  if (formato === "zip") {
    const emps = [...new Set(detalhes.flatMap(([, t]) => t.linhas.map((l) => l.Empreendimento)))].sort(ordem);
    const arqs = [];
    for (const e of emps.length ? emps : ["Geral"]) arqs.push([`comparativo_${r.modo}_${slug(e)}.xlsx`,
      await planilha(ExcelJS, completas((t) => tabela(t.linhas.filter((l) => l.Empreendimento === e), t.colunas)))]);
    return { nome: `comparativos_${r.modo}_${q}.zip`, bytes: await compactar(JSZip, arqs), tipo: "application/zip" };
  }
  if (formato === "por_emp") {
    const usados = new Set(["Resumo"]);
    const abas = detalhes.flatMap(([p, t]) => porEmpreendimento(t).map(([e, x]) => [nomeAba(`${p}_${e}`, usados), x]));
    return excel(`comparativo_${r.modo}_${q}.xlsx`, await planilha(ExcelJS, [["Resumo", r.resumo], ...abas]));
  }
  return excel(`comparativo_${r.modo}_${q}.xlsx`, await planilha(ExcelJS, completas((t) => t)));
}
