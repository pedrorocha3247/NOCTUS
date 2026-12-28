/**
 * Limites de poder por competente (relatórios "Relação de Competentes e Poderes" do SCK, um PDF por empresa).
 *
 * Cobre só o tipo "SOLICITAÇÃO DE NUMERÁRIO", que é o que aparece na coluna "Poder" do relatório conferido aqui. Cada limite
 * está em OTN: o limite em reais é limite_otn × valor do OTN, configurável na tela.
 *
 * OS DADOS NÃO FICAM NESTE ARQUIVO (28/12/2026): vêm do banco, por cadastros.js, porque o site é público e a relação traz o
 * nome de quem aprova e até que valor. Ficam em config_noctus, chave "cadastro_poderes":
 *   código da empresa → número do competente → { nome, poderes: { número: limite em OTN } }
 *
 * Se a Momentum publicar uma nova relação, os números ficam desatualizados até alguém alterar o cadastro no banco.
 */
let PODERES = null;
/** Chamado só por cadastros.js. */
export function definirPoderes(relacao) { PODERES = relacao; }

/** "MARIA S." → ["MARIA","S"]; sem acento, maiúsculo, sem pontuação. */
const normalizarNome = (s) =>
  (s || "")
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .toUpperCase().replace(/[^A-Z0-9 ]/g, " ")
    .trim().split(/\s+/).filter(Boolean);

/**
 * O nome do competente no relatório de solicitações vem truncado pela
 * largura da coluna ("MARIA S." em vez de "MARIA SILVA SOUZA") — por
 * isso o cruzamento é por PREFIXO de cada palavra, não por igualdade.
 * Retorna null quando a empresa não tem dados de poderes (silêncio, não
 * é erro); [] quando não achou ninguém; mais de um item quando o nome
 * truncado bate com mais de uma pessoa (nomes parecidos).
 */
function candidatos(empresaCodigo, nomeTruncado) {
  const emp = PODERES[empresaCodigo];
  if (!emp) return null;
  const alvo = normalizarNome(nomeTruncado);
  if (!alvo.length) return [];
  return Object.entries(emp).filter(([, c]) => {
    const nome = normalizarNome(c.nome);
    return alvo.length <= nome.length && alvo.every((p, i) => nome[i] && nome[i].startsWith(p));
  });
}

/**
 * Confere se o poder que o competente usou cobre o valor da solicitação.
 *
 * Devolve o texto do apontamento, ou null quando não há nada a apontar —
 * o que inclui os casos em que simplesmente não dá pra verificar (empresa
 * sem relação de poderes carregada, OTN não configurado): "só o que é
 * objetivo e verificável", mesmo princípio das outras regras do parser.
 */
export function verificarPoder(empresaCodigo, competenteTexto, poderTexto, valor, otn) {
  if (!PODERES) throw new Error("relação de poderes não carregada");   // sem a relação, silêncio pareceria "poder ok"
  const poderNum = parseInt(poderTexto, 10);
  if (!poderTexto || isNaN(poderNum)) return null;
  const cands = candidatos(empresaCodigo, competenteTexto);
  if (cands === null) return null;
  const nomeTexto = (competenteTexto || "").trim();
  if (!cands.length)
    return `Competente "${nomeTexto}" não encontrado na relação de poderes da empresa`;
  if (cands.length > 1)
    return `Competente "${nomeTexto}" é ambíguo na relação de poderes ` +
           `(${cands.length} pessoas possíveis) — confira o poder manualmente`;
  const [numComp, comp] = cands[0];
  const chave = Object.keys(comp.poderes).find((k) => parseInt(k, 10) === poderNum);
  if (!chave)
    return `Poder ${poderNum} não está cadastrado para o competente ${numComp} - ${comp.nome}`;
  if (!otn || otn <= 0) return null;
  const limiteReais = comp.poderes[chave] * otn;
  if (valor > limiteReais + 0.005)
    return `Valor excede o limite do poder ${poderNum} para o competente ${numComp} - ${comp.nome}`;
  return null;
}
