/**
 * Conciliações Bancárias — NOCTUS. Quais contas estão habilitadas para conciliar.
 *
 * O cadastro de contas NÃO é refeito aqui: é o da Conferência (CONTAS_EMPRESA). Só se acrescenta o CÓDIGO DA CONTA NO SCK,
 * que aparece na linha "Conta: 1000000 - BANCO ITAÚ - C/C 12.345-6" do relatório.
 *
 * Desde 28/12/2026 os dois vêm do banco (o site é público). Para habilitar uma conta nova, acrescente uma linha em
 * config_noctus, chave "cadastro_contas", campo "sck": { "<agência>/<conta>" só com dígitos: "código no SCK" }.
 * A empresa aparece sozinha na tela, com a conta nova embaixo dela. Conta que recebe transferência e paga fornecedores em
 * lote também entra em "conciliacao": { "<agência>/<conta>": "pagamento" }; sem isso, valem as regras de recebimento.
 */
import { CONTAS_EMPRESA } from "../conferencia/contas.js";
import { codigosSck, perfisConciliacao } from "../conferencia/cadastros.js";

const soDigitos = (v) => String(v ?? "").replace(/\D/g, "");
const chaveConta = (agencia, conta) => `${soDigitos(agencia)}/${soDigitos(conta)}`;

/** Código do banco que aparece no nome ("Itaú - 341" → "341"); vazio quando não há. */
export function codigoBanco(banco) {
  const m = /(\d{3})\s*$/.exec(String(banco || "").trim());
  return m ? m[1] : "";
}

/**
 * Contas habilitadas, já com o código do SCK e um id estável para a tela.
 * O id é o próprio código do SCK, que é único por conta.
 */
export function contasHabilitadas() {
  const codigos = codigosSck(), perfis = perfisConciliacao();
  return CONTAS_EMPRESA
    .map((c) => {
      const chave = chaveConta(c.agencia, c.conta), codigoSck = codigos[chave];
      return codigoSck ? { ...c, codigoSck, id: codigoSck, banco3: codigoBanco(c.banco), perfil: perfis[chave] || "recebimento" } : null;
    })
    .filter(Boolean);
}

/** Empresas com ao menos uma conta habilitada, em ordem alfabética. */
export function empresasHabilitadas() {
  const porEmpresa = new Map();
  for (const c of contasHabilitadas()) {
    if (!porEmpresa.has(c.codigo)) {
      porEmpresa.set(c.codigo, { codigo: c.codigo, empresa: c.empresa, aba: c.aba, contas: [] });
    }
    porEmpresa.get(c.codigo).contas.push(c);
  }
  return [...porEmpresa.values()].sort((a, b) => a.empresa.localeCompare(b.empresa, "pt-BR"));
}

/** Conta pelo id (= código do SCK). */
export function contaPorId(id) {
  return contasHabilitadas().find((c) => c.id === String(id)) || null;
}
