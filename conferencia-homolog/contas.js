/**
 * Conta bancária → empresa. Serve para identificar a empresa dona de cada bloco de solicitações no relatório em EXCEL: ao
 * contrário do PDF (que já sai filtrado por uma empresa), o Excel sai com "Filial: 0 - Todos", com todas as empresas juntas.
 * O que separa um bloco do outro é a linha de cabeçalho de banco, algo como
 *
 *   BANCO ITAU S/A Ag. 0000 - C/C 12.345-6
 *
 * empresaPorConta() casa o número da conta dessa linha com o cadastro.
 *
 * OS DADOS NÃO FICAM NESTE ARQUIVO (28/12/2026): vêm do banco, por cadastros.js, porque o site é público. Para incluir ou
 * corrigir uma conta, altere config_noctus, chave "cadastro_contas", campo "contas":
 *   { empresa, aba, codigo, banco, agencia, conta, cnpj }
 *
 *  - O número da conta sozinho é a chave (nenhuma conta é de duas empresas); banco, agência e CNPJ são documentação.
 *  - "empresa" (nome curto) e "aba" são os de ABAS_EMPRESA (conferencia.js); "codigo" é o código oficial, chave também da
 *    relação de poderes. Código errado confere o poder contra o limite de OUTRA empresa: só cadastrar com confirmação do Rocha.
 *  - É cadastro manual: conta nova não aparece sozinha. empresaPorConta() devolve null e a solicitação sai com apontamento.
 */
export let CONTAS_EMPRESA = [];
/** Chamado só por cadastros.js. */
export function definirContas(lista) { CONTAS_EMPRESA = Object.freeze(lista.map((c) => Object.freeze({ ...c }))); }

/**
 * Tira espaço (inclusive não separável), ponto de milhar, hífen do dígito verificador e caixa: "12.345-6", "12345 - 6" e
 * "123456" viram todos "123456". O hífen entrou em 28/09/2026 porque o SCK imprime algumas contas com o número todo junto,
 * sem hífen. Se um dia duas contas só se distinguirem pelo hífen, passariam a colidir aqui.
 */
const normalizarConta = (s) => String(s || "").replace(/ /g, " ").replace(/[\s.\-]/g, "").toUpperCase();

/**
 * Acha a empresa dona de uma conta, pelo número da conta (agência é
 * ignorada na busca — ver o porquê no comentário da tabela acima).
 * Devolve {empresa, aba, codigo, banco, agencia, conta, cnpj} ou null
 * quando a conta não está cadastrada. As 13 empresas cadastradas aqui têm
 * "codigo" confirmado (ver lista no comentário da tabela); uma empresa
 * nova, ainda não cadastrada, simplesmente não aparece — devolve null.
 */
export function empresaPorConta(conta) {
  if (!CONTAS_EMPRESA.length) throw new Error("cadastro de contas não carregado");   // nunca "conta não cadastrada" por falta de dado
  const alvo = normalizarConta(conta);
  if (!alvo) return null;
  return CONTAS_EMPRESA.find((c) => normalizarConta(c.conta) === alvo) || null;
}

/**
 * Nome OFICIAL de cada empresa, por código — a mesma "relação oficial de
 * empresas" que o Rocha confirmou em 22/09/2026 (ver comentário de
 * CONTAS_EMPRESA acima, onde estão os 13 códigos). Usado só pra MONTAR o
 * rótulo "CÓDIGO - NOME" do relatório em EXCEL (parser.js: meta.empresa),
 * no mesmo formato que o PDF já usa — mas ali o texto vem PRONTO, impresso
 * pelo próprio SCK na caixa do cabeçalho (às vezes o nome completo, às
 * vezes só um apelido curto tipo "SLIM" — o SCK não é consistente, não dá
 * pra prever sem ver o PDF real de cada empresa). O Excel não traz esse
 * texto em lugar nenhum do arquivo (conferido em 23/09/2026: só existe
 * "Filial: 0 - Todos" uma vez, no topo, sem nome por empresa) — por isso
 * aqui ele é MONTADO a partir do código, com o nome que o Rocha confirmou.
 *
 * ATENÇÃO — regra confirmada pelo Rocha em 23/09/2026: o nome aqui precisa
 * ser IDÊNTICO ao texto que o próprio SCK imprime no PDF daquela empresa —
 * não uma versão "arrumada" (Title Case, com acentuação corrigida, etc.).
 * Só que o SCK não é consistente ENTRE empresas: cada nome é o que foi
 * digitado no cadastro daquela empresa dentro do SCK, então uma pode sair
 * com acento e cedilha (13) e outra sem (15, 30), uma por extenso (15, 90)
 * e outra só a sigla/apelido (16). Não dá pra normalizar por regra — só
 * conferindo o PDF real de cada empresa.
 *
 * Confirmados contra o texto real de um PDF (ou, no caso de 13/30, contra o
 * grupo "sem data" da tela de retomada, que carrega solicitações extraídas
 * de PDF real — mesma fonte, mesma garantia):
 *   13 - achado em 23/09/2026 (tela "sem data")
 *   15, 16 - conferidos por extração direta de PDF real (pdftotext)
 *   30, 90 - achados em 23/09/2026 (tela "sem data"); o 90 foi o que revelou
 *            o problema: a relação oficial trazia "IRM (Instituto)" — o
 *            apelido/sigla que o Rocha usa no dia a dia — mas o PDF do SCK
 *            imprime "INSTITUTO RUBENS MENEGHETTI" por extenso. O Excel
 *            dessa empresa tinha saído como "90 - IRM (Instituto)" em vez
 *            de bater com o que o PDF sempre mostrou — foi daí que veio
 *            esta regra.
 *   26, 28, 40, 70, 91, 95, 96 - confirmados pelo Rocha em 23/09/2026 (tela
 *            "sem data"), fechando a lacuna que este comentário apontava:
 *            eram as 7 entradas que só tinham o nome da relação oficial,
 *            sem checagem contra PDF real. Note as diferenças de caixa e
 *            acentuação em relação ao que estava aqui antes (ex.: "M3
 *            Assets Holding S.A." virou "M3 ASSETS HOLDING S.A.", "RVM"
 *            sozinho virou o nome por extenso) — é exatamente o padrão já
 *            visto em 13/15/16/30/90: o PDF manda, mesmo quando "foge" da
 *            formatação bonita da relação oficial.
 *
 * EXCEÇÃO — código 27: o PDF do SCK imprime "ASSOCIACAO BRAS.DEF.DO
 * DESENV.SUST.DO M.AMBIENTE" (confirmado em 23/09/2026, mesma fonte acima),
 * mas por pedido explícito do Rocha o rótulo aqui usa o apelido curto
 * "ABRASMA" em vez do nome oficial por extenso — o nome completo deixava o
 * rótulo "código - nome" grande demais nas telas/planilhas que o exibem.
 * Este é o ÚNICO código da tabela que foge de propósito da regra "idêntico
 * ao PDF" no parágrafo acima — não "corrija de volta" pro texto do PDF
 * achando que é uma divergência esquecida; é intencional.
 */
export const NOME_OFICIAL_POR_CODIGO = {
  "13": "PRAIA VERDE EMPREENDIMENTOS E PARTICIPAÇÕES S.A",
  "15": "MOMENTUM EMPREENDIMENTOS IMOBILIARIOS LTDA.",
  "16": "SLIM",
  "26": "M3 ASSETS HOLDING S.A.",
  "27": "ABRASMA",
  "28": "REALIZA - SOLUÇÕES IMOBILIÁRIAS E FINANCEIRAS LTDA",
  "30": "KASIL PARTICIPACOES LTDA.",
  "40": "RVM EMPREENDIMENTOS IMOBILIÁRIOS LTDA.",
  "70": "M5 EMPREENDIMENTOS IMOBILIÁRIOS S.A.",
  "90": "INSTITUTO RUBENS MENEGHETTI",
  "91": "POSTO SANTA BARBARA",
  "95": "PICK MONEY COMPANHIA SECURITIZADORA DE CREDITOS",
  "96": "MMH HOLDING S.A.",
};

/** "15 - Momentum Empreendimentos Imobiliários Ltda." — ou null se o código não tiver nome oficial cadastrado. */
export function rotuloEmpresa(codigo) {
  const nome = codigo && NOME_OFICIAL_POR_CODIGO[codigo];
  return nome ? `${codigo} - ${nome}` : null;
}
