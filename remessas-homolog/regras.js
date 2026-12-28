/**
 * Remessas — regras de negócio (migradas do conferencia.app em 28/12/2026, sem mudança de lógica).
 *
 * Validação: confere as parcelas de cada lote com os valores cadastrados em Configurações.
 * Comparação: casa os lotes do mês anterior com os do mês atual.
 *
 * Só contas e regras (sem tela, sem rede), para testar em Node contra o sistema original. Os valores esperados
 * NÃO ficam neste arquivo: vêm de Configurações (servidor).
 */
import { strip, splitlines, round2, ordem } from "./python.js";

const W = "[\\p{L}\\p{N}_]";
const S = "[\\s\\x1c-\\x1f\\x85]";
const LOTE = `(?<!${W})(\\d{2,4}\\.[A-Z0-9\\u0399\\u039A]{2}\\.\\d{1,4})(?!${W})`;
const reLote = () => new RegExp(LOTE, "gu");
const RE_PARCELA = new RegExp(
  `^(?!(?:DÉBITOS|ENCARGOS|DESCONTO|PAGAMENTO|TOTAL(?!${S}*A PAGAR)|Limite p/))${S}*` +
  `([A-Za-zÀ-ú](?:[A-Za-zÀ-ú.\\-/\\d]|${S})+?)${S}+([\\d.,]+)(?=${S}{2,}|\\t|$)`);
const RE_NUMERO = /^([\d.,]+)$/;
const RE_TOTAL_DIREITA = new RegExp(`${S}{4,}(DÉBITOS DO MÊS ANTERIOR|ENCARGOS POR ATRASO|PAGAMENTO EFETUADO)${S}+[\\d.,]+$`);

const CABECALHOS = ["Remessa para Conferência", "Página", "Banco", "IMOBILIARIOS", "Débitos do Mês", "Vencimento", "Lançamentos",
  "Programação", "Carta", "DÉBITOS", "ENCARGOS", "PAGAMENTO", "TOTAL", "Limite p/", "TOTAL A PAGAR", "PAGAMENTO EFETUADO",
  "DESCONTO"].map((h) => h.toUpperCase());

/**
 * Folga de arredondamento: só PARA MAIS. Pode passar do esperado em até 4 centavos; ficar abaixo, nem 1 centavo.
 * Na comparação vale o mesmo: subida de até 4 centavos passa, qualquer queda aparece.
 */
export const TOLERANCIA = 0.04;
const EPS = 1e-6;

/** Começo do código do lote → empreendimento. */
export const EMPREENDIMENTO_POR_LOTE = Object.freeze({
  "04": "RSCI", "05": "RSCIV", "06": "RSCII", "07": "RSCV", "08": "RSCIII", "09": "IATE", "10": "MARINA",
  "11": "NVI", "12": "NVII", "13": "SBRRI", "14": "SBRRII", "15": "SBRRIII",
});
export const SEM_CLASSE = "NAO_CLASSIFICADO";
export const MODOS = Object.freeze({ boleto: "Boleto", debito_credito: "Débito/Crédito", ccb_realiza: "CCB/Realiza" });
const PARCELAS_CCB = ["Alienação Fiduciária CCB", "Financiamento Realiza CCB", "Encargos Não Pagos CCB",
  "Débito por pagamento a menor CCB", "Crédito por pagamento a maior CCB", "Negociação Alienação CCB"];

/* ------------------------------------------------------------ leitura dos valores e rótulos */
export function normalizarValor(v) {
  let s = strip(v).replaceAll("R$", "").replace(/[ \u00a0]/g, "");
  const virg = s.includes(","), ponto = s.includes(".");
  if (virg && ponto) s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replaceAll(".", "").replaceAll(",", ".") : s.replaceAll(",", "");
  else if (virg) s = s.replaceAll(",", ".");
  else if (ponto && s.split(".").length > 2) { const p = s.split("."); s = p.slice(0, -1).join("") + "." + p[p.length - 1]; }
  return /^[+-]?(\d+\.?\d*|\.\d+)$/.test(s) ? round2(Number(s)) : 0;
}

const limparRotulo = (l) => strip(strip(strip(l.replace(new RegExp(`^TAMA${S}*[-–—]${S}*`, "i"), ""))
  .replace(new RegExp(`${S}+-${S}+\\d+/\\d+$`), "")).replace(new RegExp(`${S}{2,}`, "g"), " "));

export function empreendimentoDoLote(lote) {
  let p = strip(lote.split(".")[0]);
  if (/^\d+$/.test(p)) p = String(Number(p)).padStart(2, "0");
  return EMPREENDIMENTO_POR_LOTE[p] || SEM_CLASSE;
}

/** Reserva: só vale quando o começo do lote é desconhecido. */
export function empreendimentoDoArquivo(nomeArquivo, cfg) {
  const base = String(nomeArquivo || "").split("/").pop();
  const ponto = base.lastIndexOf(".");
  const nome = (ponto > 0 ? base.slice(0, ponto) : base).toUpperCase();
  for (const k of Object.keys(cfg.EMP_MAP)) if (nome.endsWith(k)) return k;
  return nome.includes("SBRR") ? "SBRR" : null;
}

/** Parcela → lista de valores aceitos. Lista vazia = só confere presença. */
export function valoresEsperados(emp, modo, cfg) {
  if (modo === "ccb_realiza") return Object.fromEntries(PARCELAS_CCB.map((p) => [p, []]));
  const f = Object.fromEntries(Object.entries(cfg.BASE_FIXOS).map(([k, v]) => [k, (Array.isArray(v) ? v : [v]).map(Number)]));
  if (modo === "boleto" && cfg.EMP_MAP[emp]) {
    for (const campo of ["Melhoramentos", "Fundo de Transporte"]) {
      if (campo in cfg.EMP_MAP[emp]) f[campo] = [Number(cfg.EMP_MAP[emp][campo])];
    }
  }
  return f;
}

/* ------------------------------------------------------------ blocos, cliente e parcelas */
function fatiarBlocos(texto) {
  const t = texto.replace(reLote(), "\n$1");
  const m = [...t.matchAll(reLote())];
  return m.map((x, i) => [x[1], strip(t.slice(x.index, i + 1 < m.length ? m[i + 1].index : t.length))]).filter(([, b]) => b);
}

function nomeCliente(bloco) {
  for (const linha of bloco.split("\n").slice(0, 6)) {
    const l = strip(linha.replace(reLote(), ""));
    if (!l) continue;
    const semEspaco = [...l.replaceAll(" ", "")];
    const M = l.toUpperCase();
    if ([...l].length > 5 && l.includes(" ") && semEspaco.filter((c) => /\p{L}/u.test(c)).length / semEspaco.length > 0.7 &&
        !CABECALHOS.some((h) => M.includes(h)) && !/\d{2}\/\d{2}\/\d{4}/.test(l) &&
        !["TOTAL", "BANCO", "03-", "LIMITE P/", "PÁGINA"].some((p) => M.startsWith(p))) return l;
  }
  return "Nome não localizado";
}

/** `repetidas` recebe o que foi deixado de lado: só o primeiro valor de cada parcela conta (regra do original). */
function extrairParcelas(bloco, repetidas = []) {
  const itens = new Map();
  const pos = bloco.indexOf("Lançamentos");
  const linhas = splitlines(pos !== -1 ? bloco.slice(pos) : bloco);
  let pular = false;
  linhas.forEach((linha, i) => {
    const total = RE_TOTAL_DIREITA.exec(linha);
    const l = strip(total ? linha.slice(0, total.index) : linha);
    if (!l || ["LANÇAMENTOS", "DÉBITOS DO MÊS"].includes(l.toUpperCase())) return;
    if (pular) { pular = false; return; }
    const m = RE_PARCELA.exec(l);
    if (m) {
      const rot = limparRotulo(m[1]);
      if (rot && !itens.has(rot)) { itens.set(rot, normalizarValor(m[2])); return; }
      if (rot) repetidas.push({ Parcela: rot, usado: itens.get(rot), ignorado: normalizarValor(m[2]) });
    }
    if (!/\p{L}/u.test(l) || itens.has(limparRotulo(l))) return;
    // rótulo sozinho na linha, com o valor na linha seguinte
    let j = i + 1;
    while (j < linhas.length && !strip(linhas[j])) j++;
    const n = j < linhas.length && RE_NUMERO.exec(strip(linhas[j]));
    if (!n) return;
    const rot = limparRotulo(l);
    if (rot && !itens.has(rot)) { itens.set(rot, normalizarValor(n[1])); pular = true; }
  });
  return itens;
}

/* ------------------------------------------------------------ validação */
/** Tabela = { colunas: [nomes, na ordem], linhas: [objetos] } */
export function tabela(linhas, colunas = null) {
  const c = colunas ? [...colunas] : [];
  if (!colunas) for (const l of linhas) for (const k of Object.keys(l)) if (!c.includes(k)) c.push(k);
  return { colunas: c, linhas };
}
const juntar = (ts) => tabela(ts.flatMap((t) => t.linhas));

/** Um PDF → { todas, cobertura, divergencias, repetidas } */
export function validarTexto(texto, modo, reserva, cfg) {
  const todas = [], cobertura = [], divergencias = [], repetidas = [];
  for (const [lote, bloco] of fatiarBlocos(texto)) {
    // o código do lote manda; o nome do arquivo só entra quando o começo do lote é desconhecido
    let emp = empreendimentoDoLote(lote);
    if (emp === SEM_CLASSE && reserva && reserva !== "SBRR") emp = reserva;
    const quem = { Empreendimento: emp, Lote: lote, Cliente: nomeCliente(bloco) };
    const dobradas = [];
    const itens = extrairParcelas(bloco, dobradas);
    const certos = valoresEsperados(emp, modo, cfg);
    for (const d of dobradas) if (d.Parcela in certos) repetidas.push({ ...quem, ...d });
    for (const [rot, val] of itens) todas.push({ ...quem, Parcela: rot, Valor: val });

    const cob = { ...quem };
    for (const k of Object.keys(certos)) cob[k] = itens.has(k) ? itens.get(k) : null;
    const vistos = Object.keys(certos).filter((k) => cob[k] !== null);
    cob.QtdParc_Alvo = vistos.length;
    cob.Parc_Alvo = vistos.join(", ");
    cobertura.push(cob);

    for (const rot of vistos) {
      const val = cob[rot], aceitos = certos[rot];
      if (!aceitos.length || aceitos.some((v) => val - v >= -EPS && val - v <= TOLERANCIA + EPS)) continue;
      const ref = aceitos.reduce((m, v) => (Math.abs(val - v) < Math.abs(val - m) ? v : m));
      divergencias.push({ ...quem, Parcela: rot, "Valor no Documento": val,
        "Valor Correto": aceitos.map((v) => v.toFixed(2)).join(" ou "), "Diferença": round2(val - ref) });
    }
  }
  return { todas, cobertura, divergencias, repetidas };
}

const TOTAIS = ["TOTAL A PAGAR", "DESCONTO", "DÉBITOS DO MÊS", "DÉBITOS DO MÊS ANTERIOR", "ENCARGOS POR ATRASO", "PAGAMENTO EFETUADO"];
const TOTAIS_VALIDACAO = [...TOTAIS, "DEBITOS DO MES", "DEBITOS DO MES ANTERIOR"];
const semTotais = (ls, lista) => ls.filter((l) => {
  const p = strip(l.Parcela).toUpperCase();
  return !lista.includes(p) && !p.startsWith("TOTAL BANCO");
});

/** arquivos: [{ nome, texto }] (só os que deram para ler) */
export function validarArquivos(arquivos, modo, cfg) {
  const porArquivo = arquivos.map(({ nome, texto }) => {
    const r = validarTexto(texto, modo, empreendimentoDoArquivo(nome, cfg), cfg);
    const com = (ls) => tabela(ls.map((l) => ({ Arquivo: nome, ...l })));
    return { nome, todas: com(semTotais(r.todas, TOTAIS_VALIDACAO)), cobertura: com(r.cobertura), divergencias: com(r.divergencias), repetidas: com(r.repetidas) };
  });
  const todas = juntar(porArquivo.map((a) => a.todas));
  const cobertura = juntar(porArquivo.map((a) => a.cobertura));
  const divergencias = juntar(porArquivo.map((a) => a.divergencias));
  const emps = [...new Set(cobertura.linhas.map((l) => l.Empreendimento))].filter((e) => e !== SEM_CLASSE).sort(ordem);
  return { modo, porArquivo, todas, cobertura, divergencias, empreendimentos: emps, totalLotes: cobertura.linhas.length,
           repetidas: juntar(porArquivo.map((a) => a.repetidas)).linhas,
           semLotes: porArquivo.filter((a) => !a.cobertura.linhas.length).map((a) => a.nome),
           naoClassificados: cobertura.linhas.filter((l) => l.Empreendimento === SEM_CLASSE).length };
}

/* ------------------------------------------------------------ comparação */
/** No Débito/Crédito e no CCB, arquivo com nome terminado em empreendimento é boleto: o original recusa. */
export function arquivoTrocado(nome, modo, cfg) {
  return modo !== "boleto" && !!empreendimentoDoArquivo(nome, cfg);
}

const chaveDe = (l, campos) => campos.map((c) => l[c]).join("\u0001");
function agrupar(ls, campos) {
  const m = new Map();
  for (const l of ls) { const k = chaveDe(l, campos); if (!m.has(k)) m.set(k, []); m.get(k).push(l); }
  return m;
}
/** Junção completa, com o resultado na ordem das chaves (como o sistema original). Repetidos combinam todos com todos. */
function casar(ant, atu, campos) {
  const a = agrupar(ant, campos), b = agrupar(atu, campos);
  const amostra = new Map([...b, ...a].map(([k, [l]]) => [k, l]));
  const chaves = [...amostra.keys()].sort((x, y) => {
    const p = amostra.get(x), q = amostra.get(y);
    for (const c of campos) { const o = ordem(p[c], q[c]); if (o) return o; }
    return 0;
  });
  return chaves.flatMap((k) => (a.get(k) || [null]).flatMap((x) => (b.get(k) || [null]).map((y) => [x, y])));
}

export function compararArquivos(anteriores, atuais, modo, cfg) {
  const lados = [anteriores, atuais].map((arqs) => arqs.map(({ nome, texto }) => validarTexto(texto, modo, empreendimentoDoArquivo(nome, cfg), cfg)));
  const ler = (lado) => lado.flatMap((r) => r.todas)
    // o nome só serve para casar: caixa e espaços diferentes não viram "removido + adicionado"
    .map((l) => ({ ...l, chave: strip(l.Cliente).toUpperCase() }));
  const ant = ler(lados[0]), atu = ler(lados[1]);
  const ehTotal = (l) => strip(l.Parcela).toUpperCase() === "TOTAL A PAGAR";
  const L = ["Empreendimento", "Lote", "chave"];
  const totAnt = ant.filter(ehTotal), totAtu = atu.filter(ehTotal);

  const pares = casar(semTotais(ant, TOTAIS), semTotais(atu, TOTAIS), [...L, "Parcela"]).map(([a, b]) => ({
    Empreendimento: (b || a).Empreendimento, Lote: (b || a).Lote, Cliente: (b || a).Cliente, Parcela: (b || a).Parcela,
    "Valor Anterior": a ? a.Valor : null, "Valor Atual": b ? b.Valor : null }));

  const unicos = (ls) => [...new Map(ls.map((l) => [chaveDe(l, [...L, "Cliente"]), l]).reverse()).values()].reverse();
  const lotesAnt = unicos(ant), lotesAtu = unicos(atu);
  const casados = casar(lotesAnt, lotesAtu, L);
  const comTotal = (ls, tot, campo) => {
    const m = agrupar(tot, L);
    return ls.flatMap((l) => (m.get(chaveDe(l, L)) || [null]).map((t) =>
      ({ Empreendimento: l.Empreendimento, Lote: l.Lote, Cliente: l.Cliente, [campo]: t ? t.Valor : null })));
  };
  const adicionados = comTotal(casados.filter(([a]) => !a).map(([, b]) => b), totAtu, "Total Atual");
  const removidos = comTotal(casados.filter(([, b]) => !b).map(([a]) => a), totAnt, "Total Anterior");

  const nos2 = pares.filter((p) => p["Valor Anterior"] !== null && p["Valor Atual"] !== null)
    .map((p) => ({ ...p, "Diferença": round2(p["Valor Atual"] - p["Valor Anterior"]) }));
  const divergencias = nos2.filter((p) => p["Diferença"] < -EPS || p["Diferença"] > TOLERANCIA + EPS);
  const sem = (p, c) => { const { [c]: _, ...r } = p; return r; };
  const novas = pares.filter((p) => p["Valor Anterior"] === null).map((p) => sem(p, "Valor Anterior"));
  const saidas = pares.filter((p) => p["Valor Atual"] === null).map((p) => sem(p, "Valor Atual"));

  const soma = (ls, c) => round2(ls.reduce((s, l) => s + (l[c] || 0), 0));
  const lotesAlterados = new Set(divergencias.map((d) => d.Lote)).size;
  const resumo = [
    ["Lotes Mês Anterior", lotesAnt.length, soma(totAnt, "Valor")], ["Lotes Mês Atual", lotesAtu.length, soma(totAtu, "Valor")],
    ["Lotes Adicionados", adicionados.length, soma(adicionados, "Total Atual")],
    ["Lotes Removidos", removidos.length, soma(removidos, "Total Anterior")],
    ["Parcelas com Valor Alterado", lotesAlterados, soma(divergencias, "Diferença")],
  ].map(([n, q, t]) => ({ " ": n, LOTES: q, TOTAIS: t }));

  const B = ["Empreendimento", "Lote", "Cliente"];
  return { modo, repetidas: lados[1].flatMap((r) => r.repetidas), resumo: tabela(resumo, [" ", "LOTES", "TOTAIS"]),
    adicionados: tabela(adicionados, [...B, "Total Atual"]), removidos: tabela(removidos, [...B, "Total Anterior"]),
    divergencias: tabela(divergencias, [...B, "Parcela", "Valor Anterior", "Valor Atual", ...(divergencias.length ? ["Diferença"] : [])]),
    parcelasNovas: tabela(novas, [...B, "Parcela", "Valor Atual"]),
    parcelasRemovidas: tabela(saidas, [...B, "Parcela", "Valor Anterior"]) };
}

/* ------------------------------------------------------------ configurações */
/** Ordem das parcelas e dos empreendimentos no relatório. O banco (jsonb) não guarda a ordem dos campos, então ela fica aqui. */
const ORDEM_EMP = ["NVI", "NVII", "RSCI", "RSCII", "RSCIII", "RSCIV", "RSCV", "IATE", "MARINA", "SBRRI", "SBRRII", "SBRRIII"];
const ORDEM_FIXOS = ["Taxa de Conservação", "Contrib. Social SLIM", "Contribuição ABRASMA - Bronze", "Contribuição ABRASMA - Prata", "Contribuição ABRASMA - Ouro"];
const emOrdem = (o, lista) => Object.fromEntries([...lista.filter((k) => k in o), ...Object.keys(o).filter((k) => !lista.includes(k)).sort(ordem)].map((k) => [k, o[k]]));

/** Confere o formato antes de usar ou gravar. Devolve null se algo estiver faltando ou inválido (nunca valida com valor errado). */
export function lerConfiguracao(v) {
  const num = (x) => typeof x === "number" && Number.isFinite(x) && x >= 0;
  if (!v || typeof v.EMP_MAP !== "object" || typeof v.BASE_FIXOS !== "object" || !v.EMP_MAP || !v.BASE_FIXOS) return null;
  const emps = Object.values(v.EMP_MAP), fixos = Object.values(v.BASE_FIXOS);
  if (!emps.length || !fixos.length) return null;
  if (!emps.every((e) => e && num(e.Melhoramentos) && num(e["Fundo de Transporte"]))) return null;
  if (!fixos.every((f) => Array.isArray(f) && f.every(num))) return null;
  return { EMP_MAP: emOrdem(v.EMP_MAP, ORDEM_EMP), BASE_FIXOS: emOrdem(v.BASE_FIXOS, ORDEM_FIXOS) };
}

const real = (n) => `R$ ${Number(n).toFixed(2)}`;
/** O que mudou entre duas configurações, para o histórico. */
export function alteracoes(antes, depois) {
  const l = [];
  for (const [emp, vals] of Object.entries(depois.EMP_MAP)) for (const [campo, novo] of Object.entries(vals)) {
    const a = antes.EMP_MAP[emp]?.[campo];
    if (a !== undefined && round2(a) !== round2(novo)) l.push({ campo: `${emp} — ${campo}`, antes: real(a), depois: real(novo) });
  }
  for (const [nome, novo] of Object.entries(depois.BASE_FIXOS)) {
    const a = antes.BASE_FIXOS[nome];
    if (a !== undefined && JSON.stringify(a) !== JSON.stringify(novo)) {
      l.push({ campo: nome, antes: a.map(real).join(" / "), depois: novo.map(real).join(" / ") });
    }
  }
  return l;
}
