/**
 * Controle Bancário — NOCTUS. Quadro de lançamento das transferências interempresas (31/12/2026, pedido do Rocha).
 *
 * O ícone de olho de cada transferência abre os dados para lançá-la no sistema: contas, histórico, competente e poder.
 *
 * OS DADOS NÃO FICAM NESTE ARQUIVO, porque o site é público. Vêm da planilha "Financeiro Empresas" e estão no banco, em
 * config_noctus, chave "cadastro_transferencias" (lê quem tem o módulo liberado; altera só administrador):
 *   { fonte, atualizado, poder, competentes: [{ nome, codigo }], segundo: { competente, poder, titulo },
 *     rotas: { "<quem envia>><quem recebe>": { conta, conta_ref, opcoes: [{ historico, conta2, conta2_ref }] } } }
 * "opcoes" tem mais de um item quando a planilha traz mais de um histórico para o par (Praia Verde: Itaú e Bradesco); desde
 * 31/12/2026 o quadro abre no histórico dos bancos daquela transferência.
 * "entre_contas" (31/12/2026): transferência entre contas da mesma empresa, pela aba Saldo do Dia:
 *   { "<linha que envia>><linha que recebe>": { historico, origem, destino } }, origem e destino = conta banco no sistema.
 *
 * Par fora do cadastro nunca é deduzido: o quadro avisa. Só a conta fica aqui (sem tela, sem rede), para testar em Node.
 */
export const CHAVE_CADASTRO = "cadastro_transferencias";

const texto = (v) => typeof v === "string" && v.trim() !== "";
const numero = (v) => typeof v === "string" && /^\d+$/.test(v);

/** O cadastro veio inteiro? Pela metade não serve: um campo vazio poderia ser lançado sem ninguém notar. */
export function cadastroValido(c) {
  return !!c && Array.isArray(c.competentes) && c.competentes.length > 0 &&
    c.competentes.every((x) => texto(x?.nome) && numero(x?.codigo)) && numero(c.poder) &&
    numero(c.segundo?.competente) && numero(c.segundo?.poder) && texto(c.segundo?.titulo) &&
    !!c.rotas && typeof c.rotas === "object" && Object.values(c.rotas).every((r) => numero(r?.conta) &&
      Array.isArray(r.opcoes) && r.opcoes.length > 0 && r.opcoes.every((o) => texto(o?.historico) && numero(o?.conta2)));
}

const limpo = (t) => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase();
/** Índice do histórico que cita os dois bancos, cada um do seu lado do "X"; -1 se nenhum citar. */
export function opcaoDosBancos(opcoes, bancoDe, bancoPara) {
  return opcoes.findIndex((o) => {
    const [de, para] = limpo(o.historico).split(/\s+X\s+/);
    return !!para && de.includes(limpo(bancoDe)) && para.includes(limpo(bancoPara));
  });
}
/** Transferência entre contas da mesma empresa: { historico, origem, destino, poder, titulo, competente } ou null. */
export function montarQuadroInterno(cadastro, de, para, escolha = {}) {
  const chave = `${de}>${para}`, m = cadastro.entre_contas;
  const r = m && Object.hasOwn(m, chave) ? m[chave] : null;
  if (!r || !texto(r.historico)) return null;
  return { historico: r.historico, origem: numero(r.origem) ? r.origem : "", destino: numero(r.destino) ? r.destino : "", poder: cadastro.poder,
           titulo: cadastro.segundo.titulo, competente: cadastro.competentes.find((c) => c.codigo === escolha.competente)?.codigo || "" };
}

/**
 * Dados do quadro de UMA transferência. escolha = { opcao: índice do histórico, competente: código }.
 * bancos = { de, para }: escolhe o histórico certo quando há mais de um. Devolve null se o par (ou o histórico desses bancos)
 * não estiver no cadastro. Os códigos do 2º lançamento são fixos e nunca saem do competente escolhido.
 */
export function montarQuadro(cadastro, de, para, escolha = {}, bancos = null) {
  const chave = `${de}>${para}`;
  const rota = Object.hasOwn(cadastro.rotas, chave) ? cadastro.rotas[chave] : null;
  if (!rota) return null;
  const certo = bancos ? opcaoDosBancos(rota.opcoes, bancos.de, bancos.para) : 0;
  if (certo < 0) return null;
  const indice = rota.opcoes[escolha.opcao] ? escolha.opcao : certo;
  const opcao = rota.opcoes[indice];
  return {
    historicos: rota.opcoes.map((o) => o.historico), indice,
    primeiro: { conta: rota.conta, origem: rota.conta_ref || "", historico: opcao.historico, poder: cadastro.poder,
                competente: cadastro.competentes.find((c) => c.codigo === escolha.competente)?.codigo || "" },
    segundo: { conta: opcao.conta2, origem: opcao.conta2_ref || "", ...cadastro.segundo },
  };
}
