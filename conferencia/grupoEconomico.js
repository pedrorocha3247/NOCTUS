/**
 * CNPJs de empresas do MESMO GRUPO econômico (Momentum/Grupo Kasil): alerta quando o FAVORECIDO de uma solicitação é, ele
 * mesmo, uma empresa do grupo. Pedido do Rocha em 23/09/2026. Não é necessariamente irregular (pode ser repasse legítimo),
 * mas é diferente de pagar um fornecedor externo e merece atenção na conferência.
 *
 * OS DADOS NÃO FICAM NESTE ARQUIVO (28/12/2026): vêm do banco, por cadastros.js, porque o site é público. Ficam em
 * config_noctus, chave "cadastro_grupo": [{ rotulo, cnpj, gerente?, municipio? }], com duas listas do Rocha: as filiais dos
 * empreendimentos (RSC/NV/SBRR) e as empresas do grupo, com o CNPJ do lado de vendas.
 *
 * Divergências em aberto, que o Rocha decide: o código 27 tem aqui um CNPJ diferente do cadastro de contas; o código 28 tem
 * nome comercial diferente do oficial, com o mesmo CNPJ. O código 91 aparece duas vezes de propósito (duas pessoas jurídicas).
 */
let grupoPorDigitos = null;
/** Chamado só por cadastros.js. */
export function definirGrupo(lista) { grupoPorDigitos = new Map(lista.map((e) => [normalizarCnpj(e.cnpj), e])); }

/** Tira tudo que não é dígito — o CNPJ do relatório pode vir formatado (12.345.678/0001-99) ou não. */
const normalizarCnpj = (s) => String(s || "").replace(/\D/g, "");

/**
 * Verifica se o CNPJ do favorecido é de uma empresa do próprio grupo —
 * devolve o texto do apontamento, ou null quando não há nada a apontar.
 * Comparação por dígitos (normalizarCnpj), pra não depender do CNPJ do
 * relatório vir formatado exatamente igual ao cadastrado aqui.
 */
export function verificarGrupoEconomico(cpfCnpj) {
  if (!grupoPorDigitos) throw new Error("cadastro do grupo não carregado");
  const alvo = normalizarCnpj(cpfCnpj);
  if (!alvo) return null;
  const achado = grupoPorDigitos.get(alvo);
  if (!achado) return null;
  return `Favorecido é empresa do grupo (${achado.rotulo}) — confira se é repasse entre empresas`;
}
