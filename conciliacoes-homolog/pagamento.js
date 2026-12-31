/**
 * Conciliações Bancárias — NOCTUS. Regras da conta de PAGAMENTO (31/12/2026, aprovadas pelo Rocha).
 *
 * É a conta que recebe uma transferência da Momentum e paga fornecedores no mesmo dia. O banco debita em LOTE (SISPAG) e o
 * SCK lança um a um, por isso as regras da conta de recebimento (composicao.js) não servem aqui. Quais contas usam este
 * perfil vem do cadastro no banco (config_noctus, "cadastro_contas", campo "conciliacao").
 *
 *   P1 Transferência da Momentum (extrato) × transferência do SCK, uma a uma, pelo mesmo valor.
 *   P2 SOMA dos SISPAG × SOMA das saídas do SCK. A modalidade do SISPAG (PIX, crédito em conta) não muda nada (Rocha).
 *      Quais lançamentos formam cada lote é só informação, e só aparece quando existe UMA combinação possível.
 *   P3 Tarifa: procura a do SCK de mesmo valor; sem par, vai para "Lançar no SCK".
 *   P4 Devolução de pagamento: procura entrada de mesmo valor no SCK; sem par, vai para "Lançar no SCK".
 *   P5 Rendimentos: iguais à regra 1.5 da conta de recebimento.
 *   Conferências, que não entram na soma: saldo anterior × abertura no SCK, e o "Saldo Extrato/Conta" digitado no SCK × OFX.
 *
 * Diferença = BANCO − SCK. As saídas aparecem negativas. A situação só é "conferido" sem NENHUM item pendente: valores que se
 * anulam na soma não escondem divergência.
 */
import { tipoExtrato } from "./composicao.js";

const cent = (n) => Math.round(Number(n || 0) * 100);
const r2 = (n) => cent(n) / 100;
const igual = (a, b) => cent(a) === cent(b);
const soma = (l, f) => l.reduce((s, x) => s + cent(f(x)), 0) / 100;
const comSinal = (x) => (x.direcao === "saida" ? -x.valor : x.valor);

/* ------------------------------------------------------------ classificação */
const TARIFA = /\bTAR(IFAS?)?\b/i, DEVOLUCAO = /\bDEV(OL|\b)|\bESTORN/i, TRANSFERENCIA = /\bTRANSF/i;
/** Tipo do lançamento do extrato pelo histórico e pela direção. */
export function tipoPagamento(t) {
  const m = String(t.memo || "");
  if (tipoExtrato(m) === "rendimento") return "rendimento";
  if (t.direcao === "saida") return TARIFA.test(m) ? "tarifa" : /\bSISPAG\b/i.test(m) ? "sispag" : "outro";
  if (DEVOLUCAO.test(m)) return "devolucao";
  return /\bMOMENTUM\b/i.test(m) ? "transferencia" : "outro";
}
/** Favorecido no histórico do SCK: "- FULANO DE TAL 000…, ADIANT. …" → "FULANO DE TAL". */
export function favorecido(historico) {
  return String(historico || "").replace(/^[\s-]+/, "").split(",")[0].replace(/[\s\d./-]+$/, "").trim();
}

/* ------------------------------------------------------------ lotes */
const LIMITE = 150000;   // combinações guardadas; acima disso não informa o lote (a conferência pela soma não depende disto)
/** Índices do ÚNICO subconjunto de `valores` que soma `alvo` (em centavos); null se não houver ou se houver mais de um. */
export function combinacaoUnica(valores, alvo) {
  let somas = new Map([[0, { n: 1, itens: null }]]);
  for (let i = 0; i < valores.length; i++) {
    const novas = new Map(somas);
    for (const [s, c] of somas) {
      const t = s + valores[i];
      if (t > alvo) continue;
      const ja = novas.get(t);
      novas.set(t, ja ? { n: 2, itens: ja.itens } : { n: c.n, itens: { i, antes: c.itens } });
    }
    if (novas.size > LIMITE) return null;
    somas = novas;
  }
  const achado = somas.get(alvo);
  if (!achado || achado.n !== 1) return null;
  const saida = [];
  for (let p = achado.itens; p; p = p.antes) saida.push(p.i);
  return saida.reverse();
}
/** [{ memo, valor, itens }] quando todos os lotes têm uma combinação só e não disputam lançamento; senão []. */
export function identificarLotes(sispag, saidas) {
  if (sispag.length < 2 || saidas.length < 2) return [];
  const valores = saidas.map((l) => cent(l.valor));
  const ordem = [...sispag].sort((a, b) => a.valor - b.valor);
  const livres = new Set(valores.keys());
  const lotes = [];
  for (const t of ordem.slice(0, -1)) {
    const ids = combinacaoUnica(valores, cent(t.valor));
    if (!ids || ids.some((i) => !livres.has(i))) return [];
    ids.forEach((i) => livres.delete(i));
    lotes.push({ memo: t.memo, valor: t.valor, itens: ids.map((i) => saidas[i]) });
  }
  const maior = ordem[ordem.length - 1], resto = [...livres].map((i) => saidas[i]);
  if (!igual(soma(resto, (l) => l.valor), maior.valor)) return [];
  lotes.push({ memo: maior.memo, valor: maior.valor, itens: resto });
  return lotes;
}

/* ------------------------------------------------------------ regras */
const plural = (n, um, varios) => `${n} ${n === 1 ? um : varios}`;

/** Mesmo formato de comporDiferenca, mais { perfil, situacao, saldoExtrato }. Devolve null se faltar um dos arquivos. */
export function comporPagamento({ sck = null, ofx = null } = {}) {
  if (!sck || !ofx) return null;
  const dia = sck.data?.iso || null;
  const banco = (ofx.lancamentos || []).filter((t) => t.data && (!dia || t.data.iso === dia))
    .map((t) => ({ ...t, categoria: tipoPagamento(t), usado: false }));
  const contabil = (sck.lancamentos || []).map((l) => ({ ...l, usado: false }));
  const doTipo = (c) => banco.filter((t) => t.categoria === c);
  const regras = [], componentes = [];
  const parDe = (t, serve) => contabil.find((l) => !l.usado && l.direcao === t.direcao && igual(l.valor, t.valor) && serve(l));
  const conciliar = (regra, rotulo, t, l) => {
    t.usado = l.usado = true;
    regras.push({ regra, rotulo, banco: r2(comSinal(t)), sck: r2(comSinal(l)), diferenca: 0, situacao: "conferido", detalhe: t.memo });
  };
  const semPar = (regra, rotulo, t, situacao, detalhe, componente) => {
    t.usado = true;
    regras.push({ regra, rotulo, banco: r2(comSinal(t)), sck: null, diferenca: r2(comSinal(t)), situacao, detalhe });
    componentes.push({ valor: r2(comSinal(t)), data: t.data, historico: t.memo, fitid: t.fitid, ...componente });
  };

  /* P1 transferências */
  for (const t of doTipo("transferencia")) {
    const par = parDe(t, (l) => TRANSFERENCIA.test(l.historico));
    if (par) conciliar("P1", "Transferência da Momentum", t, par);
    else semPar("P1", "Transferência da Momentum", t, "divergente", "Não há transferência de mesmo valor no SCK.",
      { grupo: "divergencia", tipo: "transferenciaSemPar", descricao: "Transferência da Momentum sem par no SCK", tratamento: "Conferir a transferência no SCK" });
  }

  /* P3 tarifas e P4 devoluções: antes dos pagamentos, para a parte delas no SCK não entrar na soma */
  for (const t of doTipo("tarifa")) {
    const par = parDe(t, (l) => TARIFA.test(l.historico));
    if (par) conciliar("P3", "Tarifa bancária", t, par);
    else semPar("P3", "Tarifa bancária", t, "pendente", "Não há tarifa de mesmo valor no SCK.",
      { grupo: "lancar", tipo: "tarifa", descricao: "Tarifa bancária", tratamento: "Lançar no SCK" });
  }
  for (const t of doTipo("devolucao")) {
    const par = parDe(t, (l) => DEVOLUCAO.test(l.historico)) || parDe(t, (l) => !TRANSFERENCIA.test(l.historico));
    if (par) conciliar("P4", "Devolução de pagamento", t, par);
    else semPar("P4", "Devolução de pagamento", t, "pendente", "Não há entrada de mesmo valor no SCK.",
      { grupo: "lancar", tipo: "devolucao", descricao: "Devolução de pagamento", tratamento: "Identificar o pagamento devolvido e lançar no SCK" });
  }

  /* P2 SISPAG × saídas do SCK, pela soma */
  const sispag = doTipo("sispag"), saidas = contabil.filter((l) => !l.usado && l.direcao === "saida");
  if (sispag.length || saidas.length) {
    const b = r2(soma(sispag, comSinal)), s = r2(soma(saidas, comSinal)), dif = r2(b - s), confere = igual(b, s);
    [...sispag, ...saidas].forEach((x) => { x.usado = true; });
    regras.push({ regra: "P2", rotulo: "Pagamentos (SISPAG)", banco: b, sck: s, diferenca: dif, situacao: confere ? "conferido" : "divergente",
      detalhe: `${plural(sispag.length, "débito", "débitos")} SISPAG no extrato · ${plural(saidas.length, "lançamento", "lançamentos")} de saída no SCK`,
      lotes: confere ? identificarLotes(sispag, saidas) : [] });
    if (!confere) componentes.push({ grupo: "divergencia", tipo: "pagamentos", valor: dif,
      descricao: dif < 0 ? "O banco pagou mais do que o SCK lançou" : "O SCK lançou mais do que o banco pagou",
      tratamento: dif < 0 ? "Conferir se falta lançamento no SCK" : "Conferir pagamento não efetivado ou lançado a mais no SCK" });
  }

  /* P5 rendimentos */
  const adicionados = (sck.adicionados?.linhas || []).map((l) => ({ ...l, usado: false }));
  for (const t of doTipo("rendimento")) {
    t.usado = true;
    const ja = adicionados.find((a) => !a.usado && a.direcao === t.direcao && igual(a.valor, t.valor) && (!a.data || a.data.iso === t.data.iso));
    if (ja) { ja.usado = true; continue; }
    componentes.push({ grupo: "adicionar", tipo: "rendimentoNovo", descricao: "Rendimento novo no extrato", valor: r2(comSinal(t)),
      tratamento: "Adicionar na conciliação do SCK", data: t.data, historico: t.memo, fitid: t.fitid });
  }
  if (adicionados.length) {
    componentes.push({ grupo: "validar", tipo: "adicionados", descricao: "Rendimentos já adicionados na conciliação", valor: r2(sck.adicionados.total),
      tratamento: "Validar: já constam na conciliação, não lançar de novo",
      linhas: adicionados.map(({ data, historico, valor, direcao }) => ({ data, historico, valor, direcao })) });
  }

  /* o que não se encaixou */
  for (const t of banco.filter((x) => !x.usado)) {
    componentes.push({ grupo: "divergencia", tipo: "extratoSemRegra", valor: r2(comSinal(t)), data: t.data, historico: t.memo, fitid: t.fitid,
      descricao: t.direcao === "entrada" ? "Entrada que não é da Momentum" : "Saída que não é SISPAG nem tarifa",
      tratamento: "Identificar e lançar ou justificar" });
  }
  for (const l of contabil.filter((x) => !x.usado)) {
    componentes.push({ grupo: "divergencia", tipo: "sckSemRegra", descricao: "Entrada no SCK sem correspondente no extrato", valor: r2(-comSinal(l)),
      tratamento: "Conferir o lançamento no SCK", data: l.data, historico: l.historico });
  }

  /* saldo */
  const saldoBanco = ofx.saldoDoDia?.valor ?? null, saldoSck = sck.resumo?.contabil ?? null;
  const diferencaSaldo = saldoBanco == null || saldoSck == null ? null : r2(saldoBanco - saldoSck);
  const doGrupo = (g) => componentes.filter((c) => c.grupo === g);
  const grupos = Object.fromEntries(["lancar", "adicionar", "validar", "divergencia"].map((g) => [g, r2(soma(doGrupo(g), (c) => c.valor))]));
  const explicado = r2(soma(componentes, (c) => c.valor));
  const semOrigem = diferencaSaldo == null ? null : r2(diferencaSaldo - explicado);
  const fecha = semOrigem != null && igual(semOrigem, 0);
  const saldoAnterior = conferirSaldoAnterior({ sck, ofx }), saldoExtrato = conferirSaldoExtrato({ sck, ofx });
  const diverge = !fecha || doGrupo("divergencia").length || [saldoAnterior, saldoExtrato].some((c) => c?.situacao === "divergente");
  const situacao = diferencaSaldo == null ? "indefinido" : diverge ? "divergente"
    : doGrupo("lancar").length || doGrupo("adicionar").length ? "pendente" : "conferido";
  return { perfil: "pagamento", regras, componentes, grupos, diferencaSaldo, explicado, semOrigem, fecha, situacao, saldoAnterior, saldoExtrato };
}

const comparar = (banco, sck) => ({ banco, sck, diferenca: r2(banco - sck), situacao: igual(banco, sck) ? "conferido" : "divergente", motivo: null });
/**
 * SALDO ANTERIOR do extrato × abertura no SCK = Saldo Contábil − movimento do dia + adicionados de dias anteriores.
 * Vale com o Saldo Extrato/Conta preenchido ou não (a comparação com a Diferença Geral só valia com ele zerado).
 */
export function conferirSaldoAnterior({ sck, ofx }) {
  const banco = ofx?.saldoAnterior?.valor ?? null, contabil = sck?.resumo?.contabil ?? null;
  if (banco == null || contabil == null) return null;
  const antes = (sck.adicionados?.linhas || []).filter((l) => !l.data || !sck.data || l.data.iso < sck.data.iso);
  return comparar(banco, r2(contabil - soma(sck.lancamentos || [], comSinal) + soma(antes, comSinal)));
}
/** "Saldo Extrato/Conta" que o responsável digitou no SCK × saldo do dia no extrato. Zerado = ainda não preenchido. */
export function conferirSaldoExtrato({ sck, ofx }) {
  const banco = ofx?.saldoDoDia?.valor ?? null, digitado = sck?.resumo?.saldoExtrato ?? null;
  if (banco == null || digitado == null) return null;
  if (igual(digitado, 0) && !igual(banco, 0)) {
    return { banco, sck: digitado, diferenca: null, situacao: "indefinido", motivo: "O Saldo Extrato/Conta ainda não foi preenchido no SCK." };
  }
  return comparar(banco, digitado);
}
