/**
 * Controle Bancário — NOCTUS. Aba "Fluxo de Transferência" (24/12/2026; por conta bancária desde 31/12/2026, pedidos do Rocha).
 *
 * Liga as SAÍDAS do dia aos SALDOS do Saldo do Dia (mesma data) e monta a relação de transferências para que cada CONTA
 * feche o dia com saldo entre R$ 1.000 e R$ 2.000.
 *
 * Regras:
 *  - A conta é por CONTA BANCÁRIA, nunca pelo saldo total da empresa: saldo + entradas do grupo já no relatório de débito −
 *    saídas daquela conta (contas-fluxo.js). Transferência já lançada no SCK conta nas duas pontas, então não é pedida de novo.
 *  - Falta saldo quando a conta tem saída (ou saldo negativo) e fecharia abaixo de R$ 1.000. O valor sugerido leva o
 *    fechamento a cerca de R$ 1.500, em múltiplos de R$ 500 (ex.: saída 20.000, saldo 1.000 → transferir 20.500).
 *  - Quem envia nunca fecha abaixo de R$ 1.500.
 *  - Só existe transferência por uma rota de ROTAS: entre empresas (tabela "Comunicação entre Empresas" + históricos) e entre
 *    contas da mesma empresa (históricos "Entre Empresas"), conforme a planilha "Financeiro Empresas".
 *  - Primeiro o dinheiro da própria empresa; transferência de outra empresa só para o que faltar. Quando não há rota direta,
 *    o valor passa por outra conta (repasse), como já é feito hoje (ex.: M5 → KASIL → MOMENTUM).
 *  - Conta com movimento e sem saldo informado não é calculada nem usada como origem: saldo desconhecido nunca vira zero.
 *
 * Só a conta fica aqui (sem tela, sem rede), para testar em Node. Tudo em centavos inteiros.
 */
import { CODIGO_FLUXO, nomeEmpresaFluxo } from "./debito.js";
import { LINHAS_SALDO } from "./saldo.js";
import { CODIGO_SALDO, movimentoPorLinha } from "./contas-fluxo.js";

/** Faixa de fechamento (centavos). */
export const FAIXA = Object.freeze({ minimo: 100000, alvo: 150000, maximo: 200000, multiplo: 50000 });

/** Código → nome mostrado na aba, na ordem da tabela do Rocha. */
export const NOMES = Object.freeze({
  "15": "MOMENTUM", "30": "KASIL", "95": "PICK MONEY", "13": "PRAIA VERDE", "16": "SLIM", "91": "POSTO PLAZA", "96": "MMH",
  "28": "REALIZA", "70": "M5", "90": "IRM", "26": "M3", "40": "RVM", "27": "ABRASMA",
});
export const ORDEM = Object.freeze(["15", "30", "95", "13", "16", "91", "96", "28", "70", "90", "26", "40", "27"]);

/** Tabela "Comunicação entre Empresas" (24/12/2026): quem ENVIA → para quem pode enviar. Mudou a tabela? Mude só aqui. */
export const CONVERSA = Object.freeze({
  "15": ["30", "90", "16", "70"],                    // MOMENTUM: Kasil, IRM, Slim, M5
  "30": ["15", "13", "40", "28", "26", "70", "27"],  // KASIL: Momentum, Praia Verde, RVM, Realiza, M3, M5, Abrasma
  "95": ["30"], "13": ["30"], "16": ["15"], "91": ["96"], "96": ["91"], "28": ["30"], "70": ["30"], "90": ["15"],
  "26": ["30"], "40": ["30"], "27": ["30"],
});

/**
 * Rotas entre CONTAS (ids da aba Saldo do Dia): quem envia → quem pode receber. Uma rota só entra aqui se a planilha
 * "Financeiro Empresas" tiver o histórico dela. Ficam de fora, por não terem histórico: Irm BB
 * e Praia Verde Daycoval. A Caixa da Momentum só envia.
 */
export const ROTAS = Object.freeze({
  // Momentum: tudo passa pelo Itaú (L13)
  "L13": ["L01", "L02", "L06", "L08", "L14", "L15", "L16", "L17", "L18", "L19", "L20"],
  "L14": ["L13"], "L15": ["L13"], "L16": ["L13"], "L17": ["L13"], "L18": ["L13"], "L19": ["L13"], "L20": ["L13"], "L21": ["L13"],
  // Kasil
  "L01": ["L13", "L04", "L05", "L07", "L22", "L23", "L08", "L25"],
  // Praia Verde (Bradesco L04, Itaú L05), Pick Money (Santander L11, Itaú L12), Posto Plaza (Itaú L09, BB L10)
  "L04": ["L01", "L05"], "L05": ["L01", "L04"], "L11": ["L12"], "L12": ["L01", "L11"], "L09": ["L24", "L10"], "L10": ["L09"],
  "L02": ["L13"], "L06": ["L13"], "L07": ["L01"], "L08": ["L01"], "L22": ["L01"], "L23": ["L01"], "L24": ["L09"], "L25": ["L01"],
});
const LINHA = new Map(LINHAS_SALDO.map((l) => [l.id, l]));
export const codigoDaLinha = (id) => CODIGO_SALDO[LINHA.get(id).empresa];
export const mesmaEmpresa = (a, b) => codigoDaLinha(a) === codigoDaLinha(b);
/** Uma transferência de outra empresa pesa mais que qualquer caminho dentro da própria. */
const custoDe = (a, b) => (mesmaEmpresa(a, b) ? 1 : 100);

const cent = (v) => Math.round(Number(v || 0) * 100);

/** Empresas do fluxo somadas por código: { empresas: [{ codigo, fluxo }], desconhecidas: [nome] } */
export function empresasPorCodigo(empresasFluxo) {
  const por = new Map(), desconhecidas = [];
  for (const e of empresasFluxo || []) {
    const codigo = CODIGO_FLUXO[nomeEmpresaFluxo(e.empresa).replace(/\s*\(.*\)\s*$/, "").trim()];
    if (codigo) por.set(codigo, (por.get(codigo) || 0) + cent(e.saidas)); else desconhecidas.push(String(e.empresa || ""));
  }
  return { empresas: [...por].map(([codigo, c]) => ({ codigo, fluxo: c / 100 })), desconhecidas };
}

/**
 * Junta fluxo, débito, lançamentos e saldos: uma posição por CONTA que tenha movimento ou saldo informado.
 * saldoDe(idLinha) → número ou null.
 */
export function montarPosicoes(empresasFluxo, saldoDe, debito = null, lancamentos = []) {
  const { empresas, desconhecidas } = empresasPorCodigo(empresasFluxo);
  const mov = movimentoPorLinha(empresas, debito, lancamentos);
  const posicoes = LINHAS_SALDO.map((l) => {
    const v = saldoDe(l.id), codigo = CODIGO_SALDO[l.empresa];
    return { id: l.id, codigo, nome: NOMES[codigo], banco: l.banco, conta: l.conta, saldo: v == null ? null : cent(v), ...mov.linhas.get(l.id) };
  }).filter((p) => p.saida !== 0 || p.entrada !== 0 || p.saldo != null)
    .sort((a, b) => ORDEM.indexOf(a.codigo) - ORDEM.indexOf(b.codigo) || a.id.localeCompare(b.id));
  return { posicoes, desconhecidas, detalhado: mov.detalhado, reservas: mov.reservas, foraDaAba: mov.foraDaAba };
}

/** Caminho com menos transferências entre empresas e, no empate, com menos transferências. { c: [contas], custo } ou null. */
function caminho(de, para) {
  const custo = new Map([[de, 0]]), veio = new Map(), aberto = new Set([de]);
  while (aberto.size) {
    const u = [...aberto].reduce((a, b) => (custo.get(b) < custo.get(a) ? b : a));
    aberto.delete(u);
    if (u === para) { const c = [u]; while (veio.has(c[0])) c.unshift(veio.get(c[0])); return { c, custo: custo.get(u) }; }
    for (const v of ROTAS[u] || []) {
      const x = custo.get(u) + custoDe(u, v);
      if (x < (custo.get(v) ?? Infinity)) { custo.set(v, x); veio.set(v, u); aberto.add(v); }
    }
  }
  return null;
}

/** Fluxo máximo de menor custo (custo = nº de transferências por onde o dinheiro passa): atende o máximo possível. */
function planoMaximo(faltas, sobras) {
  const S = "S", T = "T", arcos = [], sai = new Map();
  const arco = (u, v, cap, custo) => {
    for (const [a, b, c, k] of [[u, v, cap, custo], [v, u, 0, -custo]]) {
      if (!sai.has(a)) sai.set(a, []);
      sai.get(a).push(arcos.length); arcos.push({ u: a, v: b, cap: c, custo: k, usado: 0 });
    }
  };
  for (const [c, q] of sobras) arco(S, c, q, 0);
  for (const [c, q] of faltas) arco(c, T, q, 0);
  for (const [u, vs] of Object.entries(ROTAS)) for (const v of vs) arco(u, v, Infinity, custoDe(u, v));
  for (;;) {
    const dist = new Map([[S, 0]]), por = new Map();
    for (let mudou = true; mudou;) {
      mudou = false;
      arcos.forEach((a, i) => {
        if (a.cap - a.usado <= 0 || !dist.has(a.u)) return;
        const d = dist.get(a.u) + a.custo;
        if (d < (dist.get(a.v) ?? Infinity)) { dist.set(a.v, d); por.set(a.v, i); mudou = true; }
      });
    }
    if (!dist.has(T)) break;
    let q = Infinity;
    for (let v = T; v !== S; v = arcos[por.get(v)].u) { const a = arcos[por.get(v)]; q = Math.min(q, a.cap - a.usado); }
    for (let v = T; v !== S; v = arcos[por.get(v)].u) { const i = por.get(v); arcos[i].usado += q; arcos[i ^ 1].usado -= q; }
  }
  return new Map(arcos.filter((a) => a.usado > 0 && a.u !== S && a.v !== T && a.custo > 0).map((a) => [`${a.u}>${a.v}`, a.usado]));
}

/** Plano "de gente": cada falta usa primeiro a própria empresa; depois, uma única conta que cubra tudo, a mais próxima. */
function planoDireto(faltas, sobras) {
  const livre = new Map(sobras), plano = new Map();
  for (const [para, qtd] of faltas) {
    let resta = qtd;
    while (resta > 0) {
      const op = [...livre].filter(([, q]) => q > 0).map(([de, q]) => ({ de, q, ...caminho(de, para) })).filter((o) => o.c);
      if (!op.length) break;
      op.sort((a, b) => mesmaEmpresa(b.de, para) - mesmaEmpresa(a.de, para) || (b.q >= resta) - (a.q >= resta) || a.custo - b.custo || b.q - a.q);
      const { de, q, c } = op[0], usa = Math.min(q, resta);
      for (let i = 1; i < c.length; i++) plano.set(`${c[i - 1]}>${c[i]}`, (plano.get(`${c[i - 1]}>${c[i]}`) || 0) + usa);
      livre.set(de, q - usa); resta -= usa;
    }
  }
  // ida e volta entre as mesmas duas contas se anulam
  for (const [k, q] of [...plano]) {
    const volta = k.split(">").reverse().join(">"), r = plano.get(volta) || 0;
    if (!plano.has(k) || !r) continue;
    const m = Math.min(q, r);
    for (const [x, y] of [[k, q - m], [volta, r - m]]) if (y) plano.set(x, y); else plano.delete(x);
  }
  return plano;
}

/** Conta que está em falta fica com o que recebe antes de repassar, e ninguém repassa mais do que tem. Altera e devolve o plano. */
function reterNaFalta(plano, faltas, sobras) {
  const precisa = new Map(faltas), tem = new Map(sobras);
  for (let mudou = true; mudou;) {
    mudou = false;
    for (const [k, q] of [...plano]) {
      const de = k.split(">")[0];
      let liquido = 0;
      for (const [r, v] of plano) { const [a, b] = r.split(">"); if (b === de) liquido += v; if (a === de) liquido -= v; }
      const corta = Math.min(q, (precisa.get(de) || 0) - (tem.get(de) || 0) - liquido);
      if (corta <= 0) continue;
      if (q > corta) plano.set(k, q - corta); else plano.delete(k);
      mudou = true;
    }
  }
  return plano;
}

/** Põe em ordem de execução: quem repassa só envia depois de receber. null se houver círculo. */
function ordenar(plano) {
  let resta = [...plano].map(([k, q]) => { const [de, para] = k.split(">"); return { de, para, q }; });
  const saida = [];
  while (resta.length) {
    const prontos = resta.filter((t) => !resta.some((o) => o.para === t.de));
    if (!prontos.length) return null;
    prontos.sort((a, b) => b.q - a.q || a.para.localeCompare(b.para));
    saida.push(...prontos);
    resta = resta.filter((t) => !prontos.includes(t));
  }
  return saida;
}

/**
 * Calcula as transferências do dia. Devolve valores em centavos:
 * { transferencias: [{ n, de, para (ids das contas), valor, repasse, interna, depoisDe }], posicoes: [{...posição, antes, recebe, envia, final, falta, situacao}], semSaldo, total }
 * situacao: "semSaldo" | "falta" | "recebe" | "envia" | "repassa" | "ok" | "semSaida"
 */
export function planejar(posicoes) {
  const M = FAIXA.multiplo;
  const base = posicoes.map((p) => ({ ...p, antes: p.saldo == null ? null : p.saldo + p.entrada - p.saida }));
  const faltas = [], sobras = [];
  for (const p of base) {
    if (p.antes == null) continue;
    if (p.antes < FAIXA.minimo && (p.saida > 0 || p.antes < 0)) faltas.push([p.id, Math.round((FAIXA.alvo - p.antes) / M)]);
    else if (p.antes > FAIXA.maximo) { const q = Math.floor((p.antes - FAIXA.alvo) / M); if (q > 0) sobras.push([p.id, q]); }
  }
  // vários jeitos de montar; vale o que cobre mais, depois o de menos transferências entre empresas, depois o de menos
  // transferências no total, depois o que movimenta menos dinheiro
  const desc = [...faltas].sort((a, b) => b[1] - a[1]);
  const poucas = [...faltas].sort((a, b) => sobras.filter(([s]) => (ROTAS[s] || []).includes(a[0])).length -
    sobras.filter(([s]) => (ROTAS[s] || []).includes(b[0])).length || b[1] - a[1]);
  const liquido = (plano, c) => [...plano].reduce((s, [k, q]) => s + (k.endsWith(`>${c}`) ? q : 0) - (k.startsWith(`${c}>`) ? q : 0), 0);
  let melhor = null;
  for (const plano of [planoDireto(desc, sobras), planoDireto([...desc].reverse(), sobras), planoDireto(poucas, sobras), planoMaximo(desc, sobras)]) {
    const passos = ordenar(reterNaFalta(plano, faltas, sobras));
    if (!passos) continue;
    const nota = [-faltas.reduce((s, [c]) => s + liquido(plano, c), 0), passos.filter((t) => !mesmaEmpresa(t.de, t.para)).length, passos.length, passos.reduce((s, t) => s + t.q, 0)];
    const i = melhor ? nota.findIndex((v, k) => v !== melhor.nota[k]) : 0;
    if (!melhor || (i >= 0 && nota[i] < melhor.nota[i])) melhor = { passos, nota };
  }

  const passos = melhor ? melhor.passos : [];
  const sobraDe = new Map(sobras);
  const soma = (campo, c) => passos.filter((t) => t[campo] === c).reduce((s, t) => s + t.q, 0) * M;
  const transferencias = passos.map((t, i) => {
    // repasse: quem envia não tem o valor sozinho; precisa receber antes
    const repasse = soma("de", t.de) > (sobraDe.get(t.de) || 0) * M;
    return { n: i + 1, de: t.de, para: t.para, valor: t.q * M, repasse, interna: mesmaEmpresa(t.de, t.para),
             depoisDe: repasse ? passos.flatMap((o, j) => (o.para === t.de ? [j + 1] : [])) : [] };
  });
  const precisa = new Set(faltas.map(([c]) => c));
  const saida = base.map((p) => {
    const recebe = soma("para", p.id), envia = soma("de", p.id);
    const final = p.antes == null ? null : p.antes + recebe - envia;
    const falta = precisa.has(p.id) && final < FAIXA.minimo ? FAIXA.alvo - final : 0;
    const situacao = p.antes == null ? (p.saida ? "semSaldo" : "semSaida") : falta ? "falta" : envia && recebe ? "repassa"
      : recebe ? "recebe" : envia ? "envia" : p.saida ? "ok" : "semSaida";
    return { ...p, recebe, envia, final, falta, situacao };
  });
  return { transferencias, posicoes: saida, semSaldo: saida.filter((p) => p.situacao === "semSaldo").map((p) => `${p.nome} ${p.banco}${p.conta ? ` ${p.conta}` : ""}`),
           total: transferencias.reduce((s, t) => s + t.valor, 0) };
}
