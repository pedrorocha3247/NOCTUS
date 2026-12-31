/**
 * NOCTUS — cadastros da empresa (28/12/2026): contas bancárias, poderes dos competentes e CNPJs do grupo.
 *
 * Até 28/12/2026 esses dados ficavam escritos nos arquivos do site, que é público: qualquer pessoa conseguia baixá-los sem
 * login. Agora ficam no banco (tabela config_noctus, chaves "cadastro_*"), e só lê quem tem Conferência, Controle Bancário
 * ou Conciliações liberado em Configurações > Usuários (noctus_tem_modulo, no servidor). NUNCA volte a escrever conta, CNPJ, nome de competente ou limite no código.
 *
 * REGRA DE SEGURANÇA: sem os cadastros, nada é conferido. As funções que dependem deles param com erro em vez de responder
 * "nada a apontar", porque o silêncio pareceria aprovação (ex.: pagamento acima do limite do competente).
 *
 * Os dados ficam só na memória da página: não são guardados no navegador.
 */
import { definirContas } from "./contas.js";
import { definirPoderes } from "./poderes.js";
import { definirGrupo } from "./grupoEconomico.js";

const CHAVES = ["cadastro_contas", "cadastro_poderes", "cadastro_grupo"];
export const MSG_NAO_LIBERADO = "Este módulo não está liberado para o seu usuário. Peça a liberação ao administrador.";

let carregado = false, andamento = null, extras = {};
export const cadastrosProntos = () => carregado;

function aviso(msg, campos = {}) { return Object.assign(new Error(msg), { aviso: true, ...campos }); }
const objeto = (v) => !!v && typeof v === "object" && !Array.isArray(v);

/**
 * `buscar(caminho)` é a função servidor() de cada módulo (devolve a Response). Carrega uma vez por página; se falhar, a
 * próxima chamada tenta de novo. Só libera as regras se TUDO vier completo.
 */
export function carregarCadastros(buscar) {
  if (carregado) return Promise.resolve();
  return (andamento ??= (async () => {
    const r = await buscar(`config_noctus?select=chave,valor&chave=in.(${CHAVES.join(",")})`, { cache: "no-store" });
    const linhas = await r.json();
    if (!Array.isArray(linhas)) throw new Error("cadastros: resposta inesperada");
    if (!linhas.length) throw aviso(MSG_NAO_LIBERADO, { naoLiberado: true });
    const c = Object.fromEntries(linhas.map((l) => [l.chave, l.valor]));
    const contas = c.cadastro_contas?.contas, poderes = c.cadastro_poderes, grupo = c.cadastro_grupo;
    const completo = Array.isArray(contas) && contas.length && contas.every((x) => x?.conta && x?.empresa) &&
      objeto(c.cadastro_contas.saldo) && objeto(c.cadastro_contas.sck) && objeto(c.cadastro_contas.outros_bancos) &&
      objeto(poderes) && Object.keys(poderes).length && Object.values(poderes).every(objeto) &&
      Array.isArray(grupo) && grupo.length && grupo.every((x) => x?.cnpj && x?.rotulo);
    if (!completo) throw aviso("Os cadastros da empresa estão incompletos no servidor. Nada foi processado. Avise o Rocha.");
    definirContas(contas); definirPoderes(poderes); definirGrupo(grupo);
    extras = c.cadastro_contas;
    carregado = true;
  })().catch((e) => { andamento = null; throw e; }));
}

function parte(nome) {
  if (!carregado) throw new Error("cadastros da empresa não carregados");
  return extras[nome];
}
/** Conta de cada linha da aba Saldo do Dia: { L01: "...", ... } */
export const contasDoSaldo = () => parte("saldo");
/** "<agência>/<conta>" (só dígitos) → código da conta no SCK (Conciliações). */
export const codigosSck = () => parte("sck");
/** "<agência>/<conta>" → perfil das regras de conciliação ("pagamento"); conta fora da lista usa as de recebimento. */
export const perfisConciliacao = () => parte("conciliacao") || {};
/** Contas de outra empresa aceitas em "Outros Bancos": { código da empresa: [{ banco, agencia, conta }] } */
export const contasOutrosBancos = () => parte("outros_bancos");
