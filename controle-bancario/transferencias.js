/**
 * Controle Bancário — NOCTUS. Aba "Fluxo de Transferência" (24/12/2026, pedido do Rocha).
 *
 * Liga as SAÍDAS do Fluxo de Caixa aos SALDOS do Saldo do Dia (mesma data) e monta a relação de transferências entre
 * empresas para que cada uma feche o dia com saldo entre R$ 1.000 e R$ 2.000.
 *
 * Regras:
 *  - A conta é por EMPRESA: soma dos saldos informados das contas dela − saídas. O fluxo não diz por qual conta sai.
 *  - Falta saldo quando a empresa tem saída (ou saldo negativo) e fecharia abaixo de R$ 1.000. O valor sugerido leva o
 *    fechamento a cerca de R$ 1.500, em múltiplos de R$ 500 (ex.: saída 20.000, saldo 1.000 → transferir 20.500).
 *  - Quem envia nunca fecha abaixo de R$ 1.500.
 *  - Só há transferência de A para B se B estiver na linha de A em CONVERSA (tabela "Comunicação entre Empresas").
 *    Quando quem tem sobra não conversa direto com quem precisa, o valor passa por outra empresa (repasse),
 *    como já é feito hoje (ex.: M5 → KASIL → MOMENTUM).
 *  - Empresa sem nenhum saldo informado não é calculada nem usada como origem: saldo desconhecido nunca vira zero.
 *
 * Só a conta fica aqui (sem tela, sem rede), para testar em Node. Tudo em centavos inteiros.
 */
import { CODIGO_FLUXO, nomeEmpresaFluxo } from "./debito.js";
import { LINHAS_SALDO } from "./saldo.js";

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

/** Nome da empresa na aba Saldo do Dia → código. */
const CODIGO_SALDO = Object.freeze({
  "KASIL": "30", "IRM": "90", "PRAIA VERDE": "13", "SLIM": "16", "RVM": "40", "M5": "70", "POSTO PLAZA": "91",
  "PICK MONEY": "95", "MEI": "15", "REALIZA": "28", "M3": "26", "MMH": "96", "ABRASMA": "27",
});

const cent = (v) => Math.round(Number(v || 0) * 100);

/** Junta fluxo e saldos: uma posição por empresa que tenha saída ou saldo informado. saldoDe(idLinha) → número ou null. */
export function montarPosicoes(empresasFluxo, saldoDe) {
  const pos = new Map(ORDEM.map((c) => [c, { codigo: c, nome: NOMES[c], saida: 0, saldo: null, contas: 0, preenchidas: 0, detalhe: [] }]));
  const desconhecidas = [];
  for (const e of empresasFluxo || []) {
    const base = nomeEmpresaFluxo(e.empresa).replace(/\s*\(.*\)\s*$/, "").trim();
    const p = pos.get(CODIGO_FLUXO[base]);
    if (p) p.saida += cent(e.saidas); else desconhecidas.push(String(e.empresa || ""));
  }
  for (const l of LINHAS_SALDO) {
    const p = pos.get(CODIGO_SALDO[l.empresa]);
    if (!p) continue;
    p.contas++;
    const v = saldoDe(l.id);
    if (v == null) continue;
    p.preenchidas++;
    p.saldo = (p.saldo || 0) + cent(v);
    p.detalhe.push({ banco: l.banco, conta: l.conta, valor: cent(v) });
  }
  return { posicoes: [...pos.values()].filter((p) => p.saida !== 0 || p.saldo != null), desconhecidas };
}

/** Menor caminho (em número de transferências) de `de` até `para`, ou null. */
function caminho(de, para) {
  const veio = new Map([[de, null]]);
  const fila = [de];
  while (fila.length) {
    const u = fila.shift();
    if (u === para) { const c = []; for (let x = u; x != null; x = veio.get(x)) c.unshift(x); return c; }
    for (const v of CONVERSA[u] || []) if (!veio.has(v)) { veio.set(v, u); fila.push(v); }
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
  for (const [u, vs] of Object.entries(CONVERSA)) for (const v of vs) arco(u, v, Infinity, 1);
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
  return new Map(arcos.filter((a) => a.usado > 0 && a.u !== S && a.v !== T && a.custo === 1).map((a) => [`${a.u}>${a.v}`, a.usado]));
}

/** Plano "de gente": cada falta procura uma única empresa que cubra tudo, a mais próxima; só divide se precisar. */
function planoDireto(faltas, sobras) {
  const livre = new Map(sobras), plano = new Map();
  for (const [para, qtd] of faltas) {
    let resta = qtd;
    while (resta > 0) {
      const op = [...livre].filter(([, q]) => q > 0).map(([de, q]) => ({ de, q, c: caminho(de, para) })).filter((o) => o.c);
      if (!op.length) break;
      op.sort((a, b) => (b.q >= resta) - (a.q >= resta) || a.c.length - b.c.length || b.q - a.q);
      const { de, q, c } = op[0], usa = Math.min(q, resta);
      for (let i = 1; i < c.length; i++) plano.set(`${c[i - 1]}>${c[i]}`, (plano.get(`${c[i - 1]}>${c[i]}`) || 0) + usa);
      livre.set(de, q - usa); resta -= usa;
    }
  }
  // ida e volta entre as mesmas duas empresas se anulam
  for (const [k, q] of [...plano]) {
    const volta = k.split(">").reverse().join(">"), r = plano.get(volta) || 0;
    if (!plano.has(k) || !r) continue;
    const m = Math.min(q, r);
    for (const [x, y] of [[k, q - m], [volta, r - m]]) if (y) plano.set(x, y); else plano.delete(x);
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
    prontos.sort((a, b) => b.q - a.q || ORDEM.indexOf(a.para) - ORDEM.indexOf(b.para));
    saida.push(...prontos);
    resta = resta.filter((t) => !prontos.includes(t));
  }
  return saida;
}

/**
 * Calcula as transferências do dia. Devolve valores em centavos:
 * { transferencias: [{ n, de, para, valor, repasse, depoisDe }], posicoes: [{...posição, antes, recebe, envia, final, falta, situacao}], semSaldo, total }
 * situacao: "semSaldo" | "falta" | "recebe" | "envia" | "repassa" | "ok" | "semSaida"
 */
export function planejar(posicoes) {
  const M = FAIXA.multiplo;
  const base = posicoes.map((p) => ({ ...p, antes: p.saldo == null ? null : p.saldo - p.saida }));
  const faltas = [], sobras = [];
  for (const p of base) {
    if (p.antes == null) continue;
    if (p.antes < FAIXA.minimo && (p.saida > 0 || p.antes < 0)) faltas.push([p.codigo, Math.round((FAIXA.alvo - p.antes) / M)]);
    else if (p.antes > FAIXA.maximo) { const q = Math.floor((p.antes - FAIXA.alvo) / M); if (q > 0) sobras.push([p.codigo, q]); }
  }
  // vários jeitos de montar; vale o que cobre mais, depois o de menos transferências, depois o que movimenta menos dinheiro
  const desc = [...faltas].sort((a, b) => b[1] - a[1]);
  const poucas = [...faltas].sort((a, b) => sobras.filter(([s]) => (CONVERSA[s] || []).includes(a[0])).length -
    sobras.filter(([s]) => (CONVERSA[s] || []).includes(b[0])).length || b[1] - a[1]);
  const liquido = (plano, c) => [...plano].reduce((s, [k, q]) => s + (k.endsWith(`>${c}`) ? q : 0) - (k.startsWith(`${c}>`) ? q : 0), 0);
  let melhor = null;
  for (const plano of [planoDireto(desc, sobras), planoDireto([...desc].reverse(), sobras), planoDireto(poucas, sobras), planoMaximo(desc, sobras)]) {
    const passos = ordenar(plano);
    if (!passos) continue;
    const nota = [-faltas.reduce((s, [c]) => s + liquido(plano, c), 0), passos.length, passos.reduce((s, t) => s + t.q, 0)];
    const i = melhor ? nota.findIndex((v, k) => v !== melhor.nota[k]) : 0;
    if (!melhor || (i >= 0 && nota[i] < melhor.nota[i])) melhor = { passos, nota };
  }

  const passos = melhor ? melhor.passos : [];
  const sobraDe = new Map(sobras);
  const soma = (campo, c) => passos.filter((t) => t[campo] === c).reduce((s, t) => s + t.q, 0) * M;
  const transferencias = passos.map((t, i) => {
    // repasse: quem envia não tem o valor sozinho; precisa receber antes
    const repasse = soma("de", t.de) > (sobraDe.get(t.de) || 0) * M;
    return { n: i + 1, de: t.de, para: t.para, valor: t.q * M, repasse,
             depoisDe: repasse ? passos.flatMap((o, j) => (o.para === t.de ? [j + 1] : [])) : [] };
  });
  const precisa = new Set(faltas.map(([c]) => c));
  const saida = base.map((p) => {
    const recebe = soma("para", p.codigo), envia = soma("de", p.codigo);
    const final = p.antes == null ? null : p.antes + recebe - envia;
    const falta = precisa.has(p.codigo) && final < FAIXA.minimo ? FAIXA.alvo - final : 0;
    const situacao = p.antes == null ? (p.saida ? "semSaldo" : "semSaida") : falta ? "falta" : envia && recebe ? "repassa"
      : recebe ? "recebe" : envia ? "envia" : p.saida ? "ok" : "semSaida";
    return { ...p, recebe, envia, final, falta, situacao };
  });
  return { transferencias, posicoes: saida, semSaldo: saida.filter((p) => p.situacao === "semSaldo").map((p) => p.nome),
           total: transferencias.reduce((s, t) => s + t.valor, 0) };
}
