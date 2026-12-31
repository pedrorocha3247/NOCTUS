/**
 * Controle Bancário — NOCTUS. Movimento por CONTA BANCÁRIA (31/12/2026, pedido do Rocha).
 *
 * O fluxo de caixa só traz o total de cada empresa. Quem diz a conta é o relatório de débito: cada bloco dele começa com
 * "BANCO X Ag. Y - C/C Z". Aqui esse detalhe vira:
 *  - contasDoDebito: total por conta e, dentro de cada conta, o que foi para outra conta do grupo (guardado com o débito);
 *  - comporEmpresa: a composição do total do fluxo de UMA empresa, por conta (quadro aberto ao clicar no valor);
 *  - movimentoPorLinha: saídas e entradas de cada conta da aba Saldo do Dia (usado em Saldo do Dia e Fluxo de Transferência).
 *
 * Regras:
 *  - Nada é atribuído a uma conta por dedução. O que o relatório de débito não explica aparece em linha própria, e a soma da
 *    composição é sempre igual ao valor do fluxo.
 *  - Lançamento "Outros Bancos" entra na conta que ele informa, mesmo que seja de outra empresa (ex.: Slim paga pela Momentum).
 *  - Entrada é só o que o próprio relatório manda para uma conta cadastrada do grupo (agência + conta). Recebimento de cliente
 *    não aparece em relatório nenhum daqui.
 *  - Nome de favorecido e CPF nunca são guardados: só conta, valor e quantidade.
 *
 * Sem tela e sem rede, para testar em Node. Contas em centavos inteiros.
 */
import { CONTAS_EMPRESA } from "../conferencia/contas.js";
import { LINHAS_SALDO } from "./saldo.js";
import { CATEGORIAS } from "./lancamentos.js";

const cent = (v) => Math.round(Number(v || 0) * 100);
const real = (c) => c / 100;
export const chaveConta = (s) => String(s || "").replace(/[\s.\-]/g, "").toUpperCase();
/** "0123", "4567 - 0" e "0001-9" → "123", "4567" e "1": o relatório às vezes traz o dígito da agência. */
const chaveAgencia = (s) => String(s || "").split("-")[0].replace(/\D/g, "").replace(/^0+/, "");
/** "Itaú - 341" → "Itaú" */
export const nomeBanco = (b) => String(b || "").replace(/\s*-\s*\d+\s*$/, "").trim();

const RE_CABECALHO = /^(.*?)\s*Ag\.\s*(.+?)\s*-\s*C\/C\s*([0-9.\-\sxX]+)$/i;
const RE_ROTULO = /C\/C\s*([0-9.\-\sxX]+)$/i;
const cadastroDe = (conta) => { const k = chaveConta(conta); return k ? CONTAS_EMPRESA.find((c) => chaveConta(c.conta) === k) || null : null; };
/** Conta de destino do pagamento é do grupo? Exige agência E conta: um fornecedor pode ter o mesmo número em outra agência. */
function contaDoGrupo(agencia, conta) {
  const k = chaveConta(conta), a = chaveAgencia(agencia);
  return k && a ? CONTAS_EMPRESA.find((c) => chaveConta(c.conta) === k && chaveAgencia(c.agencia) === a) || null : null;
}

/**
 * Agrupa as solicitações do relatório de débito por conta debitada:
 * [{ codigo, banco, agencia, conta, total, qtd, grupo: [{ codigo, banco, conta, tipo, valor, qtd }] }]
 * codigo null = conta não cadastrada. tipo: "transferencia" (destinação começa com TRANSF) ou "pagamento" (ex.: aluguel).
 */
export function contasDoDebito(solicitacoes) {
  const contas = new Map();
  for (const s of solicitacoes || []) {
    const m = RE_CABECALHO.exec(String(s.bancoDebitado || "").trim());
    const cad = m && cadastroDe(m[3]);
    const chave = m ? chaveConta(m[3]) : "?";
    let c = contas.get(chave);
    if (!c) {
      c = { codigo: cad ? String(cad.codigo) : null, banco: cad ? nomeBanco(cad.banco) : m ? m[1].trim() : "Conta não identificada",
            agencia: cad ? cad.agencia : m ? m[2].trim() : "", conta: cad ? cad.conta : m ? m[3].trim() : "", total: 0, qtd: 0, grupo: new Map() };
      contas.set(chave, c);
    }
    const v = cent(s.valor);
    c.total += v; c.qtd++;
    const destino = contaDoGrupo(s.agencia, s.contaBancaria);
    if (!destino || chaveConta(destino.conta) === chave) continue;
    const tipo = /^\s*TRANSF/i.test(s.destinacao || "") ? "transferencia" : "pagamento";
    const k = `${tipo}|${chaveConta(destino.conta)}`;
    const g = c.grupo.get(k) || { codigo: String(destino.codigo), banco: nomeBanco(destino.banco), conta: destino.conta, tipo, valor: 0, qtd: 0 };
    g.valor += v; g.qtd++;
    c.grupo.set(k, g);
  }
  return [...contas.values()].map((c) => ({ ...c, total: real(c.total), grupo: [...c.grupo.values()].map((g) => ({ ...g, valor: real(g.valor) })) }));
}

/** O débito salvo já tem o detalhe por conta? (relatório importado antes de 31/12/2026 não tem) */
export const temContas = (debito) => !!debito?.empresas?.length && debito.empresas.every((e) => Array.isArray(e.contas));
export const todasContas = (debito) => (debito?.empresas || []).flatMap((e) => e.contas || []);

/**
 * Composição do valor do fluxo de uma empresa. A soma de contas + outros é SEMPRE o valor do fluxo.
 * { total, contas: [{ banco, conta, codigo, valor, qtd }], outros: [{ id, nome, valor }] }
 * outros: categorias de lançamento sem conta e o que ainda não tem explicação ("semConta"; negativo = débito maior que o fluxo).
 */
export function comporEmpresa(codigo, fluxo, debito, lancamentos) {
  const contas = new Map();
  const por = (chave, dados) => { if (!contas.has(chave)) contas.set(chave, { ...dados, valor: 0, qtd: 0 }); return contas.get(chave); };
  let resta = cent(fluxo);
  for (const c of (debito?.empresas || []).filter((e) => e.codigo != null && String(e.codigo) === String(codigo)).flatMap((e) => e.contas || [])) {
    const x = por(chaveConta(c.conta), { banco: c.banco, conta: c.conta, codigo: c.codigo });
    x.valor += cent(c.total); x.qtd += c.qtd; resta -= cent(c.total);
  }
  const categorias = new Map();
  for (const l of (lancamentos || []).filter((x) => String(x.empresa_codigo) === String(codigo))) {
    const m = l.categoria === "outros_bancos" && RE_ROTULO.exec(String(l.banco || "").trim());
    resta -= cent(l.valor);
    if (m) {
      const cad = cadastroDe(m[1]);
      por(chaveConta(m[1]), { banco: nomeBanco(cad ? cad.banco : String(l.banco).split("·")[0]), conta: cad ? cad.conta : m[1].trim(),
                              codigo: cad ? String(cad.codigo) : null }).valor += cent(l.valor);
    } else categorias.set(l.categoria, (categorias.get(l.categoria) || 0) + cent(l.valor));
  }
  const outros = CATEGORIAS.filter((c) => categorias.get(c.id)).map((c) => ({ id: c.id, nome: c.nome, valor: real(categorias.get(c.id)) }));
  if (resta) outros.push({ id: "semConta", nome: resta > 0 ? "Sem conta identificada" : "Débito fora do fluxo", valor: real(resta) });
  return { total: real(cent(fluxo)),
           contas: [...contas.values()].sort((a, b) => b.valor - a.valor).map((c) => ({ ...c, valor: real(c.valor) })), outros };
}

/** Movimentos entre contas do grupo que envolvem a empresa: [{ de, para, tipo, valor, qtd, mesmaEmpresa, entrada }] */
export function movimentosDoGrupo(codigo, debito) {
  const cod = String(codigo), lista = [];
  for (const c of todasContas(debito)) for (const g of c.grupo || []) {
    if (String(c.codigo) !== cod && g.codigo !== cod) continue;
    lista.push({ de: { codigo: c.codigo, banco: c.banco, conta: c.conta }, para: { codigo: g.codigo, banco: g.banco, conta: g.conta },
                 tipo: g.tipo, valor: g.valor, qtd: g.qtd, mesmaEmpresa: String(c.codigo) === g.codigo, entrada: String(c.codigo) !== cod });
  }
  return lista;
}

/** Nome da empresa na aba Saldo do Dia → código oficial. */
export const CODIGO_SALDO = Object.freeze({
  "KASIL": "30", "IRM": "90", "PRAIA VERDE": "13", "SLIM": "16", "RVM": "40", "M5": "70", "POSTO PLAZA": "91",
  "PICK MONEY": "95", "MEI": "15", "REALIZA": "28", "M3": "26", "MMH": "96", "ABRASMA": "27",
});
/**
 * Conta principal de pagamento: recebe a parte da saída que ainda não tem conta conhecida.
 * Praia Verde paga pelo Bradesco e recebe pelo Itaú (planilha "Financeiro Empresas", aba Praia Verde).
 */
export const PRINCIPAL = Object.freeze({
  "30": "L01", "90": "L02", "13": "L04", "16": "L06", "40": "L07", "70": "L08", "91": "L09", "95": "L12", "15": "L13",
  "28": "L22", "26": "L23", "96": "L24", "27": "L25",
});

/**
 * Conta do cadastro → linha do Saldo do Dia (L01...), ou null se a aba não tem essa conta.
 * A planilha abrevia duas contas da Momentum pelos três últimos números antes do dígito: por isso a segunda busca.
 * Linha sem número (M3, MMH, Abrasma): vale a conta única da empresa no cadastro.
 */
export function linhaDaConta(codigo, conta) {
  const k = chaveConta(conta);
  const linhas = LINHAS_SALDO.filter((l) => CODIGO_SALDO[l.empresa] === String(codigo));
  const exata = linhas.find((l) => l.conta && chaveConta(l.conta) === k);
  if (exata) return exata.id;
  const curtas = linhas.filter((l) => /^\d{3}$/.test(chaveConta(l.conta)) && k.slice(0, -1).endsWith(chaveConta(l.conta)));
  if (curtas.length === 1) return curtas[0].id;
  const unica = CONTAS_EMPRESA.filter((c) => String(c.codigo) === String(codigo));
  return linhas.length === 1 && !linhas[0].conta && unica.length === 1 && chaveConta(unica[0].conta) === k ? linhas[0].id : null;
}

/**
 * Movimento do dia por linha do Saldo do Dia, em CENTAVOS.
 * empresas: [{ codigo, nome, fluxo }] (já somadas por código).
 * { linhas: Map(id → { saida, entrada, semConta }), detalhado, reservas: [{ codigo, valor }], foraDaAba: [{ codigo, banco, conta, valor }] }
 *  - saida: débitos da conta + Outros Bancos + a parte do fluxo sem conta conhecida, reservada na conta principal (semConta);
 *  - débito maior que o fluxo vale o débito: a saída da conta nunca fica menor que o que o relatório já traz.
 */
export function movimentoPorLinha(empresas, debito, lancamentos) {
  const linhas = new Map(LINHAS_SALDO.map((l) => [l.id, { saida: 0, entrada: 0, semConta: 0 }]));
  const detalhado = temContas(debito), reservas = [], fora = new Map();
  const somar = (campo, codigo, banco, conta, valor) => {
    const id = linhaDaConta(codigo, conta);
    if (id) { linhas.get(id)[campo] += valor; return; }
    if (campo === "entrada" || !valor) return;   // entrada em conta que a aba não mostra não cobre nada
    const k = `${codigo}|${chaveConta(conta)}`;
    if (!fora.has(k)) fora.set(k, { codigo, banco, conta, valor: 0 });
    fora.get(k).valor += valor;
  };
  if (detalhado) {
    for (const c of todasContas(debito)) {
      if (c.codigo == null) { somar("saida", null, c.banco, c.conta, cent(c.total)); continue; }
      somar("saida", c.codigo, c.banco, c.conta, cent(c.total));
    }
    for (const c of todasContas(debito)) for (const g of c.grupo || []) somar("entrada", g.codigo, g.banco, g.conta, cent(g.valor));
  }
  for (const e of empresas || []) {
    let resta = cent(e.fluxo);
    if (detalhado) {
      const debitado = debito.empresas.filter((d) => String(d.codigo) === e.codigo).flatMap((d) => d.contas).reduce((s, c) => s + cent(c.total), 0);
      resta -= debitado;
    }
    for (const l of (lancamentos || []).filter((x) => String(x.empresa_codigo) === e.codigo && x.categoria === "outros_bancos" && x.valor > 0)) {
      const m = RE_ROTULO.exec(String(l.banco || "").trim()), cad = m && cadastroDe(m[1]);
      if (!cad) continue;
      const v = Math.min(cent(l.valor), Math.max(resta, 0));
      somar("saida", String(cad.codigo), nomeBanco(cad.banco), cad.conta, v); resta -= v;
    }
    if (resta > 0) {
      const l = linhas.get(PRINCIPAL[e.codigo]);
      if (l) { l.saida += resta; l.semConta += resta; reservas.push({ codigo: e.codigo, valor: resta }); }
    }
  }
  return { linhas, detalhado, reservas, foraDaAba: [...fora.values()] };
}
