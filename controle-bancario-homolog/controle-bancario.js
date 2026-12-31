/**
 * Controle Bancário — NOCTUS. Parte 1 (30/10/2026): importação do relatório de
 * fluxo de caixa e tabela das empresas com saídas na data do relatório.
 *
 * Acesso (03/11/2026): enquanto o módulo está em construção, só quem tem perfil de
 * ADMINISTRADOR vê o conteúdo; o perfil "user" continua vendo "Módulo em
 * desenvolvimento". A trava da tela é só aparência: quem garante é o banco (RLS das
 * tabelas controle_bancario_*: administrador, segundo noctus_eh_admin(), e só as
 * próprias linhas de cada um).
 *
 * Dados: cada data importada vira uma linha no servidor (usuário + data);
 * reimportar a mesma data substitui a anterior. Aparece em qualquer computador.
 *
 * Parte 2 (30/10/2026): o mesmo campo aceita o relatório de débito em conta (SCK).
 * O arquivo é reconhecido pelo conteúdo; o total de cada empresa vai para
 * controle_bancario_debito_noctus e a tabela resumo compara Fluxo × Relatório
 * da mesma data (ver debito.js).
 *
 * Exportar (03/11/2026): botão acima do selo de divergências gera o Excel da tabela resumo
 * (exportar.js: a tabela como está na tela, empresas nas colunas, com fórmulas); só com o relatório de débito importado.
 *
 * Parte 3 (03/11/2026, modelo A): lançamentos que justificam a diferença Fluxo × Relatório
 * (Outros Bancos, Desconsiderados, Numerários e Compromissos), com sinal, painel de soma,
 * "Falta justificar" e detalhe por empresa. Exclusão é lógica (ver lancamentos.js e o banco).
 *
 * Abas (09/11/2026, pedido do Rocha): "Fluxo de Caixa" (a tela de sempre) e "Saldo do Dia" (modelo M4): as mesmas empresas e
 * bancos da planilha de referência, sempre, com o saldo atual digitado à mão e guardado por DATA + linha (saldo.js,
 * controle_bancario_saldo_noctus). Dia novo = campos vazios; voltar a uma data recupera os valores.
 *
 * "Fluxo de Transferência" (24/12/2026, pedido do Rocha): cruza as saídas do fluxo com os saldos do dia e mostra as transferências
 * entre empresas a programar (transferencias.js). É só leitura: nada é gravado e nenhum pagamento é feito por aqui.
 *
 * Por conta bancária (31/12/2026, pedido do Rocha): o clique no valor de uma empresa (ou no total) abre a composição por banco e conta,
 * tirada do relatório de débito (contas-fluxo.js). O mesmo detalhe alimenta o Saldo do Dia (como cada conta fecha) e o Fluxo de
 * Transferência, que passou a decidir conta a conta e não pelo saldo total da empresa.
 *
 * Diferença da tabela resumo (09/11/2026): NA TELA, a linha Diferença (e o total do topo) mostra o que AINDA FALTA justificar de
 * cada empresa (diferença − lançamentos da empresa); justificado por completo vira "-" verde. O Excel exportado NÃO muda: continua
 * trazendo a diferença original Fluxo − Relatório (exportarResumo usa montarResumo, sem o desconto dos lançamentos).
 */
import { lerFluxoCaixa, linhasDoExcel } from "./planilha.js";
import { ehRelatorioDebito, lerDebito, montarResumo, nomeEmpresaFluxo } from "./debito.js";
import { gerarXlsxResumo, nomeArquivoResumo } from "./exportar.js";
import { CATEGORIAS, NOME_CATEGORIA, contasDaEmpresa, validarLancamento, somarPorCategoria, faltaJustificar,
         porEmpresa, situacaoDaEmpresa } from "./lancamentos.js";
import { LINHAS_SALDO, IDS_SALDO, preencherContasSaldo, lerSaldo, formatarSaldo, somarSaldos, linhaCasaComBusca } from "./saldo.js";
import { carregarCadastros, contasDoSaldo } from "../conferencia/cadastros.js";
import { situacaoModulo, telaSemModulo } from "../modulos.js";
import { planejar, montarPosicoes, empresasPorCodigo, codigoDaLinha, CONVERSA, NOMES, ORDEM } from "./transferencias.js";
import { comporEmpresa, movimentosDoGrupo, movimentoPorLinha, temContas } from "./contas-fluxo.js";
import { CHAVE_CADASTRO, cadastroValido, montarQuadro, montarQuadroInterno } from "./quadro-lancamento.js";

const SB_URL = "https://wyyqjlwzphlhnplmirlg.supabase.co";
const SB_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Ind5eXFqbHd6cGhsaG5wbG1pcmxnIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODQyMTU0MDcsImV4cCI6MjA5OTc5MTQwN30.8TEY_BZAm7P9vwuU0Eh5jzw6rgzcPOpTXk_gBU5FQJc";
const CHAVE_SESSAO = "sipep.session";
const TABELA = "controle_bancario_noctus";
const TABELA_DEBITO = "controle_bancario_debito_noctus";
const TABELA_LANC = "controle_bancario_lancamentos_noctus";
const TABELA_VALID = "controle_bancario_validacao_noctus";   // 03/11/2026: checklist opcional de validação por data e empresa
const TABELA_SALDO = "controle_bancario_saldo_noctus";       // 09/11/2026: saldo do dia por data e linha (empresa/banco)
const TAMANHO_MAXIMO = 10 * 1024 * 1024;   // 10 MB: o relatório real tem ~10 KB

const MSG_FALHA_COMUNICACAO =
  "Falha de comunicação com o servidor. Tente novamente em instantes; se o problema continuar, contate o administrador.";
const MSG_FALHA_GERAL =
  "Ocorreu uma falha inesperada. Tente novamente; se o problema continuar, contate o administrador.";

const $ = (id) => document.getElementById(id);
const esc = (t) => String(t ?? "").replace(/[&<>"']/g, (c) =>
  ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const moeda = (v) => Number(v || 0).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
/** formato contábil da planilha do Rocha: zero vira "-" */
const contabil = (v) => (Math.abs(Number(v || 0)) < 0.005 ? "-" : moeda(v));
const rotuloIso = (iso) => `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}`;
const plural = (n, um, varios) => `${n} ${n === 1 ? um : varios}`;
const listaE = (xs) => (xs.length <= 1 ? xs.join("") : `${xs.slice(0, -1).join(", ")} e ${xs[xs.length - 1]}`);

/* ------------------------------------------------------------ erros */
function registrarErro(e, oQueFalhou) {
  try { window.NoctusErros?.registrar(e, oQueFalhou); } catch { /* sem registro, segue */ }
}
/** Texto seguro para a tela: aviso legível passa; falha técnica vira mensagem padrão e vai ao registro. */
function msgErro(e, oQueFalhou, padrao = MSG_FALHA_COMUNICACAO) {
  if (e?.aviso) return e.message;
  if (e?.message === "sem-login") return `${oQueFalhou}: sua sessão expirou. Entre de novo no NOCTUS e repita a operação.`;
  registrarErro(e, oQueFalhou);
  return `${oQueFalhou}. ${padrao}`;
}
/* Toda mensagem leva o × para removê-la (regra do Rocha, 30/10/2026). O clique é tratado em ligarTela(). */
const ICONE_X = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" ' +
  'stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>';
/* Editar lançamento (04/11/2026, pedido do Rocha): botão com ícone de lápis ao lado de Excluir. */
const ICONE_LAPIS = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" ' +
  'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20l1-4L16.5 4.5a2.1 2.1 0 013 3L8 19l-4 1z"/><path d="M14 7l3 3"/></svg>';
/* Ícone de lixeira do botão Excluir (04/11/2026). */
const ICONE_LIXEIRA = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" ' +
  'stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 7h16"/><path d="M9 7V4.5h6V7"/><path d="M6.5 7l1 13h9l1-13"/><path d="M10 11v5"/><path d="M14 11v5"/></svg>';
const alerta = (tipo, html) => `<div class="alerta ${tipo}" role="${tipo === "erro" ? "alert" : "status"}">` +
  `<span class="alerta__texto">${html}</span>` +
  `<button type="button" class="alerta__x" aria-label="Remover mensagem" title="Remover mensagem">${ICONE_X}</button></div>`;

/* ------------------------------------------------------------ sessão (mesmo login do painel) */
function sessaoGravada() {
  try { return JSON.parse(localStorage.getItem(CHAVE_SESSAO) || "null"); } catch { return null; }
}
function sessaoAtual() {
  const s = sessaoGravada();
  return s && s.accessToken && s.expiresAt && s.expiresAt > Date.now() ? s : null;
}
async function renovarSessao() {
  const s = sessaoGravada();
  if (!s?.refreshToken) return null;
  try {
    const r = await fetch(`${SB_URL}/auth/v1/token?grant_type=refresh_token`, {
      method: "POST",
      headers: { apikey: SB_KEY, "Content-Type": "application/json" },
      body: JSON.stringify({ refresh_token: s.refreshToken }),
    });
    const d = await r.json().catch(() => ({}));
    if (!r.ok || !d.access_token) return null;
    const nova = { ...s, accessToken: d.access_token, refreshToken: d.refresh_token || s.refreshToken,
                   expiresAt: Date.now() + (d.expires_in || 3600) * 1000 };
    try { localStorage.setItem(CHAVE_SESSAO, JSON.stringify(nova)); } catch { /* segue com a sessão em memória */ }
    return nova;
  } catch { return null; }
}
async function tokenServidor() {
  const s = sessaoAtual() || (await renovarSessao());
  return s?.accessToken || null;
}
function idDoToken(token) {
  try {
    const b64 = token.split(".")[1].replace(/-/g, "+").replace(/_/g, "/");
    return JSON.parse(atob(b64)).sub || null;
  } catch { return null; }
}

/** O papel guardado no navegador é de administrador? (só decide o que tentar; quem decide é o servidor) */
function ehAdminNoNavegador() {
  const u = sessaoGravada()?.user;
  return !!u && Array.isArray(u.roles) && u.roles.includes("admin");
}
/** Pergunta ao servidor se o dono do token é administrador (mesma regra do resto do NOCTUS: noctus_eh_admin()). "sim", "nao" ou "falha" (sem comunicação). */
async function adminConfirmado() {
  const token = await tokenServidor();
  if (!token) return "nao";
  try {
    const r = await fetch(`${SB_URL}/rest/v1/rpc/noctus_eh_admin`, {
      method: "POST",
      headers: { apikey: SB_KEY, Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: "{}",
    });
    if (r.status === 401 || r.status === 403) return "nao";
    if (!r.ok) return "falha";
    return (await r.json()) === true ? "sim" : "nao";
  } catch { return "falha"; }
}

async function servidor(caminho, opcoes = {}, tentouRenovar = false) {
  const token = await tokenServidor();
  if (!token) throw new Error("sem-login");
  const r = await fetch(`${SB_URL}/rest/v1/${caminho}`, {
    ...opcoes,
    headers: { apikey: SB_KEY, Authorization: `Bearer ${token}`, "Content-Type": "application/json", ...(opcoes.headers || {}) },
  });
  if (r.status === 401 && !tentouRenovar) {
    if (await renovarSessao()) return servidor(caminho, opcoes, true);
    throw new Error("sem-login");
  }
  if (!r.ok) throw new Error(`HTTP ${r.status} em ${caminho.split("?")[0]}`);
  return r;
}

/* ------------------------------------------------------------ estado */
// pedido do Rocha (30/10): no máximo 5 dias por vez (3 no celular, para caber a data com o ano), setas para andar
const ehCelular = () => { try { return window.matchMedia("(max-width:560px)").matches; } catch { return false; } };
const visiveis = () => (ehCelular() ? 3 : 5);
const estado = {
  datas: new Map(),   // iso → { iso, empresas, arquivo, atualizado_em, naoSalvo }
  debitos: new Map(), // iso → { iso, empresas: [{ codigo, empresa, total, qtd, soma, confere }], arquivo, naoSalvo }
  atual: null,        // iso escolhida
  inicioDatas: 0,      // 1ª data visível na faixa de datas (no máximo visiveis() por vez)
  calMes: [2026, 0],   // [ano, mês 0-11] mostrado no calendário
  lancamentos: [],     // Parte 3: lançamentos ativos de todas as datas { id, data_relatorio, empresa_codigo, empresa, categoria, valor, banco, descricao }
  lancFalha: false,    // true quando os lançamentos não puderam ser lidos: o painel não mostra soma que poderia estar errada
  empresasResumo: [],  // empresas da tabela resumo da data aberta (com código), para o formulário de lançamento
  detalhe: null,       // código da empresa cujo detalhe de lançamentos está aberto
  detalheIso: null,    // data a que esse detalhe pertence
  confirmaExcluir: null, // id do lançamento aguardando "Sim, excluir"
  dialogoIso: null,    // data a que o formulário aberto pertence
  salvandoLanc: false,
  editandoId: null,    // id do lançamento em edição (o formulário está no modo "Editar lançamento")
  validacoes: new Map(), // Validação: "iso|chave" → { extrato, comprovantes, suprimento, baixa_compromisso }
  validFalha: false,     // true quando as validações não puderam ser lidas: nada fica verde e as caixas ficam travadas
  validAberta: false,    // a tabela de validação começa oculta (funcionalidade opcional)
  aba: "fluxo",          // aba aberta: "fluxo" (Fluxo de Caixa), "saldo" (Saldo do Dia) ou "transf" (Fluxo de Transferência)
  saldos: new Map(),     // Saldo do Dia: "iso|L01" → número (ou null = campo vazio)
  saldoFalha: false,     // true quando os saldos não puderam ser lidos: os campos ficam travados e nada é mostrado como salvo
  saldoGravando: new Map(), // "iso|L01" → quantas gravações dessa linha ainda estão a caminho
  saldoBusca: "",        // texto da busca da lista
  saldoSoVazios: false,  // mostrar só as linhas sem saldo
};

/** Aceita "POSTO SB" e "POSTO PLAZA" (relatório ou dia já gravado) e mostra sempre o nome correto. */
const comNomes = (xs) => (Array.isArray(xs) ? xs.map((e) => ({ ...e, empresa: nomeEmpresaFluxo(e.empresa) })) : []);

async function carregarSalvos() {
  const r = await servidor(`${TABELA}?select=data_relatorio,empresas,arquivo,importado_em,atualizado_em` +
    `&order=data_relatorio.desc&limit=60`);
  const linhas = await r.json();
  estado.datas.clear();
  for (const l of linhas) {
    estado.datas.set(l.data_relatorio, { iso: l.data_relatorio, empresas: comNomes(l.empresas),
      arquivo: l.arquivo, atualizado_em: l.atualizado_em });
  }
  // abre na data importada por último
  const ultima = linhas.slice().sort((a, b) => String(b.atualizado_em).localeCompare(String(a.atualizado_em)))[0];
  estado.atual = ultima ? ultima.data_relatorio : null;
}

async function carregarDebitos() {
  const r = await servidor(`${TABELA_DEBITO}?select=data_relatorio,empresas,arquivo,atualizado_em` +
    `&order=data_relatorio.desc&limit=60`);
  estado.debitos.clear();
  for (const l of await r.json()) {
    estado.debitos.set(l.data_relatorio, { iso: l.data_relatorio, empresas: comNomes(l.empresas),
      arquivo: l.arquivo, atualizado_em: l.atualizado_em });
  }
}

/** Aviso legível (vai direto para a tela, sem ser tratado como falha técnica). */
function erroAviso(texto) { const e = new Error(texto); e.aviso = true; return e; }
const CAMPOS_LANC = "id,data_relatorio,empresa_codigo,empresa,categoria,valor,banco,descricao,criado_em";

async function carregarLancamentos() {
  const LIMITE = 5000;
  const r = await servidor(`${TABELA_LANC}?select=${CAMPOS_LANC}&excluido=eq.false&order=id.asc&limit=${LIMITE}`);
  const linhas = await r.json();
  // se bateu no limite, há lançamentos que não vieram: melhor recusar do que mostrar soma incompleta
  if (!Array.isArray(linhas) || linhas.length >= LIMITE) throw new Error("lançamentos: leitura incompleta");
  estado.lancamentos = linhas.map((l) => ({ ...l, empresa: nomeEmpresaFluxo(l.empresa), valor: Number(l.valor), empresa_codigo: String(l.empresa_codigo) }));
}

async function salvarLancamento(lanc, iso) {
  const r = await servidor(`${TABELA_LANC}?select=${CAMPOS_LANC}`, {
    method: "POST",
    headers: { Prefer: "return=representation" },
    body: JSON.stringify([{ data_relatorio: iso, ...lanc }]),
  });
  const linhas = await r.json();
  if (!Array.isArray(linhas) || linhas.length !== 1) throw new Error("lançamento: servidor não devolveu a linha gravada");
  return { ...linhas[0], valor: Number(linhas[0].valor), empresa_codigo: String(linhas[0].empresa_codigo) };
}

/** Exclusão LÓGICA: marca excluido=true. Nada é apagado do banco. */
async function excluirLancamento(id) {
  const r = await servidor(`${TABELA_LANC}?id=eq.${Number(id)}&excluido=eq.false`, {
    method: "PATCH",
    headers: { Prefer: "return=representation" },
    body: JSON.stringify({ excluido: true }),
  });
  const linhas = await r.json();
  if (!Array.isArray(linhas) || linhas.length !== 1) throw new Error("lançamento: exclusão não confirmada pelo servidor");
}

/* ------------------------------------------------------------ Validação (checklist opcional, modelo 1, 03/11/2026) */
const ITENS_VALID = [["extrato", "Extrato"], ["comprovantes", "Comprovantes"], ["suprimento", "Suprimento"], ["baixa_compromisso", "Baixa Compromisso"]];
const VALID_VAZIA = { extrato: false, comprovantes: false, suprimento: false, baixa_compromisso: false };
/** Chave estável da empresa: o código oficial; sem código, o nome. */
const chaveEmpresa = (c) => (c.codigo != null && c.codigo !== "" ? String(c.codigo) : `nome:${c.empresa}`);
const validacaoDe = (iso, chave) => estado.validacoes.get(`${iso}|${chave}`) || null;
const itensMarcados = (v) => (v ? ITENS_VALID.filter(([k]) => v[k] === true).length : 0);
/** Concluída = os 4 itens marcados (e as validações lidas sem falha). */
const validada = (iso, chave) => !estado.validFalha && itensMarcados(validacaoDe(iso, chave)) === ITENS_VALID.length;

/** Lê todas as validações do usuário em páginas (nunca corta em silêncio). */
async function carregarValidacoes() {
  const PAGINA = 1000, MAX_PAGINAS = 50;
  const lidas = [];
  for (let p = 0; p < MAX_PAGINAS; p++) {
    const r = await servidor(`${TABELA_VALID}?select=data_relatorio,empresa_chave,extrato,comprovantes,suprimento,baixa_compromisso` +
      `&order=id.asc&limit=${PAGINA}&offset=${p * PAGINA}`);
    const linhas = await r.json();
    if (!Array.isArray(linhas)) throw new Error("validação: resposta inesperada do servidor");
    lidas.push(...linhas);
    if (linhas.length < PAGINA) {
      estado.validacoes.clear();
      for (const l of lidas) {
        estado.validacoes.set(`${l.data_relatorio}|${l.empresa_chave}`, {
          extrato: l.extrato === true, comprovantes: l.comprovantes === true,
          suprimento: l.suprimento === true, baixa_compromisso: l.baixa_compromisso === true });
      }
      estado.validFalha = false;
      return;
    }
  }
  throw new Error("validação: leitura incompleta");
}

async function gravarValidacao(iso, chave, empresa) {
  const v = validacaoDe(iso, chave);
  if (!v) return;
  const token = await tokenServidor();
  const uid = token && idDoToken(token);
  if (!uid) throw new Error("sem-login");
  const r = await servidor(`${TABELA_VALID}?on_conflict=auth_user_id,data_relatorio,empresa_chave`, {
    method: "POST",
    headers: { Prefer: "resolution=merge-duplicates,return=representation" },
    body: JSON.stringify([{ auth_user_id: uid, data_relatorio: iso, empresa_chave: chave, empresa: String(empresa).slice(0, 80),
      extrato: v.extrato, comprovantes: v.comprovantes, suprimento: v.suprimento, baixa_compromisso: v.baixa_compromisso }]),
  });
  const linhas = await r.json();
  if (!Array.isArray(linhas) || linhas.length !== 1) throw new Error("validação: servidor não confirmou a gravação");
}

const filaValid = new Map();   // "iso|chave" → promessa: as gravações da mesma empresa saem uma depois da outra
/** Marca/desmarca um item: a tela muda na hora; a gravação vai ao servidor em seguida, em ordem, sempre com o estado mais recente. */
function marcarValidacao(iso, chave, empresa, item, marcado) {
  const k = `${iso}|${chave}`;
  estado.validacoes.set(k, { ...(estado.validacoes.get(k) || VALID_VAZIA), [item]: marcado });
  atualizarValidacao(iso);
  const p = (filaValid.get(k) || Promise.resolve()).then(() => gravarValidacao(iso, chave, empresa)).catch(async (e) => {
    const msg = $("validacao-msg");
    if (msg) msg.insertAdjacentHTML("afterbegin", alerta("erro", esc(msgErro(e, `Não consegui gravar a validação de ${empresa}`))));
    // volta ao que o servidor realmente tem, para a tela não mostrar uma validação que não foi salva
    try { await carregarValidacoes(); } catch { estado.validFalha = true; }
    atualizarValidacao(iso);
  });
  filaValid.set(k, p);
}

/** Pinta de verde (só o texto) o nome, o Fluxo e o Relatório das empresas com os 4 itens marcados. Não mexe na estrutura da tabela. */
function pintarValidadas(iso) {
  for (const el of document.querySelectorAll("#resumo-caixa [data-chave]")) {
    el.classList.toggle("validada", validada(iso, el.dataset.chave));
  }
}

/** Tabela de validação (modelo 1): uma linha por empresa da tabela resumo, os 4 itens em colunas. */
function desenharValidacao(reg, res) {
  const bloco = $("validacao");
  if (!bloco) return;   // defensivo: na publicação o JS vai ao ar antes do HTML
  bloco.classList.remove("oculto");
  const aberta = estado.validAberta;
  const btn = $("btn-validacao");
  btn.setAttribute("aria-expanded", String(aberta));
  $("validacao-cartao").classList.toggle("oculto", !aberta);
  const cols = res.cols;
  const trava = estado.validFalha ? " disabled" : "";
  $("validacao-corpo").innerHTML = cols.map((c) => {
    const chave = chaveEmpresa(c);
    const v = validacaoDe(reg.iso, chave) || VALID_VAZIA;
    const n = itensMarcados(v);
    const caixas = ITENS_VALID.map(([k, rotulo]) =>
      `<td class="valid-cel"><label class="valid-marca"><input type="checkbox" class="valid-cb" data-item="${k}" data-chave="${esc(chave)}" ` +
      `data-empresa="${esc(c.empresa)}" aria-label="${esc(rotulo)} de ${esc(c.empresa)}"${v[k] ? " checked" : ""}${trava}></label></td>`).join("");
    const situacao = estado.validFalha ? "—" : n === ITENS_VALID.length ? "Validado" : `${n} de ${ITENS_VALID.length}`;
    return `<tr data-chave="${esc(chave)}"><th scope="row">${esc(c.empresa)}</th>${caixas}` +
      `<td class="valid-sit${n === ITENS_VALID.length && !estado.validFalha ? " ok" : ""}">${situacao}</td></tr>`;
  }).join("");
  pintarValidadas(reg.iso);
}

/** Atualiza situação, caixas e verde sem redesenhar a tabela resumo inteira (que mede colunas e quebra em faixas). */
function atualizarValidacao(iso) {
  const reg = estado.atual && estado.datas.get(estado.atual);
  if (!reg || reg.iso !== iso) return;
  const deb = estado.debitos.get(reg.iso) || null;
  desenharValidacao(reg, montarResumo(reg.empresas || [], deb));
}

/* ------------------------------------------------------------ Saldo do Dia (modelo M4, 09/11/2026) */
const chaveSaldo = (iso, id) => `${iso}|${id}`;
const saldoDe = (iso, id) => estado.saldos.get(chaveSaldo(iso, id)) ?? null;
const linhaSaldo = (id) => LINHAS_SALDO.find((l) => l.id === id);

/** Lê todos os saldos do usuário em páginas (nunca corta em silêncio). */
async function carregarSaldos() {
  const PAGINA = 1000, MAX_PAGINAS = 50;
  const lidas = [];
  for (let p = 0; p < MAX_PAGINAS; p++) {
    const r = await servidor(`${TABELA_SALDO}?select=data_relatorio,linha,saldo&order=id.asc&limit=${PAGINA}&offset=${p * PAGINA}`);
    const linhas = await r.json();
    if (!Array.isArray(linhas)) throw new Error("saldo: resposta inesperada do servidor");
    lidas.push(...linhas);
    if (linhas.length < PAGINA) {
      estado.saldos.clear();
      for (const l of lidas) estado.saldos.set(chaveSaldo(l.data_relatorio, l.linha), l.saldo == null ? null : Number(l.saldo));
      estado.saldoFalha = false;
      return;
    }
  }
  throw new Error("saldo: leitura incompleta");
}

/** Grava (upsert) o saldo de uma linha numa data. Valor nulo = campo esvaziado (não existe DELETE pela API). */
async function gravarSaldo(iso, id, valor) {
  const token = await tokenServidor();
  const uid = token && idDoToken(token);
  if (!uid) throw new Error("sem-login");
  const r = await servidor(`${TABELA_SALDO}?on_conflict=auth_user_id,data_relatorio,linha`, {
    method: "POST",
    headers: { Prefer: "resolution=merge-duplicates,return=representation" },
    body: JSON.stringify([{ auth_user_id: uid, data_relatorio: iso, linha: id, saldo: valor }]),
  });
  const linhas = await r.json();
  if (!Array.isArray(linhas) || linhas.length !== 1) throw new Error("saldo: servidor não confirmou a gravação");
}

const filaSaldo = new Map();   // "iso|linha" → promessa: as gravações da mesma linha saem uma depois da outra
/** Define o saldo: a tela muda na hora; a gravação vai ao servidor em seguida, em ordem, sempre com o valor mais recente. */
function definirSaldo(iso, id, valor) {
  const k = chaveSaldo(iso, id);
  estado.saldos.set(k, valor);
  estado.saldoGravando.set(k, (estado.saldoGravando.get(k) || 0) + 1);
  atualizarLinhaSaldo(iso, id);
  atualizarResumoSaldo(iso);
  const terminou = () => {
    const n = (estado.saldoGravando.get(k) || 1) - 1;
    if (n <= 0) estado.saldoGravando.delete(k); else estado.saldoGravando.set(k, n);
    atualizarLinhaSaldo(iso, id);
  };
  const p = (filaSaldo.get(k) || Promise.resolve()).then(() => gravarSaldo(iso, id, estado.saldos.get(k) ?? null)).then(terminou, async (e) => {
    const l = linhaSaldo(id);
    const msg = $("saldo-msg");
    if (msg) msg.insertAdjacentHTML("afterbegin", alerta("erro", esc(msgErro(e, `Não consegui gravar o saldo de ${l.empresa} (${l.banco}${l.conta ? ` ${l.conta}` : ""})`))));
    estado.saldoGravando.delete(k);
    // volta ao que o servidor realmente tem, para a tela não mostrar um saldo que não foi salvo
    try { await carregarSaldos(); } catch { estado.saldoFalha = true; }
    desenharSaldo(); desenharTransf();
  });
  filaSaldo.set(k, p);
}

function htmlLinhaSaldo(l, iso) {
  const v = saldoDe(iso, l.id), k = chaveSaldo(iso, l.id);
  const rot = `Saldo atual ${l.empresa} ${l.banco} ${l.conta || "sem conta"}`;
  return `<div class="saldo-item" role="listitem" data-linha="${l.id}">` +
    `<span class="saldo-empresa">${esc(l.empresa)}</span>` +
    `<span class="saldo-banco"><span>${esc(l.banco)}</span>${l.conta ? `<span class="saldo-conta">${esc(l.conta)}</span>` : '<span class="saldo-sem-conta">sem conta</span>'}</span>` +
    `<label class="saldo-campo"><span>R$</span><input type="text" class="saldo-input${v != null && v < 0 ? " neg" : ""}" inputmode="decimal" autocomplete="off" ` +
    `placeholder="—" data-linha="${l.id}" data-iso="${esc(iso)}" value="${esc(formatarSaldo(v))}" aria-label="${esc(rot)}"${estado.saldoFalha ? " disabled" : ""}></label>` +
    `<span class="saldo-ponto${estado.saldoGravando.has(k) ? " gravando" : v != null ? " on" : ""}" ` +
    `title="${estado.saldoGravando.has(k) ? "Salvando…" : v != null ? "Preenchido" : "Falta preencher"}"></span>` +
    `<span class="saldo-dia">${htmlDiaDaConta(iso, l.id)}</span></div>`;
}

/** Saídas e entradas de cada conta na data (centavos), do relatório de débito e dos lançamentos. */
function movimentoDaData(iso) {
  const reg = estado.datas.get(iso);
  return reg ? movimentoPorLinha(empresasPorCodigo(reg.empresas).empresas, estado.debitos.get(iso) || null, estado.lancFalha ? [] : lancamentosDaData(iso)) : null;
}
let movimentoSaldo = null;   // movimento da data aberta: refeito a cada desenho da aba
/** "Saídas 10,00 · Entradas 5,00 · Fecha com 3,00" embaixo da conta. Sem o detalhe por conta, não mostra nada. */
function htmlDiaDaConta(iso, id) {
  const m = movimentoSaldo?.detalhado && movimentoSaldo.linhas.get(id);
  if (!m || (!m.saida && !m.entrada)) return "";
  const v = saldoDe(iso, id), fecha = v == null ? null : Math.round(v * 100) + m.entrada - m.saida;
  return [m.saida ? `Saídas ${reais(m.saida)}${m.semConta ? ` (${reais(m.semConta)} sem conta no relatório)` : ""}` : "", m.entrada ? `Entradas do grupo ${reais(m.entrada)}` : "",
    fecha == null ? "Informe o saldo" : `Fecha com <b class="${fecha < 0 ? "neg" : ""}">${reais(fecha)}</b>`].filter(Boolean).join(" · ");
}

/** Atualiza só o ponto e a cor do campo de uma linha (sem refazer a lista: não tira o foco de quem está digitando). */
function atualizarLinhaSaldo(iso, id) {
  if (estado.atual !== iso) return;
  const item = document.querySelector(`#saldo-lista .saldo-item[data-linha="${id}"]`);
  if (!item) return;
  const v = saldoDe(iso, id), k = chaveSaldo(iso, id), gravando = estado.saldoGravando.has(k);
  const ponto = item.querySelector(".saldo-ponto");
  ponto.className = `saldo-ponto${gravando ? " gravando" : v != null ? " on" : ""}`;
  ponto.title = gravando ? "Salvando…" : v != null ? "Preenchido" : "Falta preencher";
  item.querySelector(".saldo-input").classList.toggle("neg", v != null && v < 0);
  item.querySelector(".saldo-dia").innerHTML = htmlDiaDaConta(iso, id);
}

function atualizarResumoSaldo(iso) {
  const { total, preenchidos } = somarSaldos(IDS_SALDO.map((id) => saldoDe(iso, id)));
  $("saldo-total").textContent = estado.saldoFalha ? "—" : `R$ ${moeda(total)}`;
  $("saldo-contagem").textContent = estado.saldoFalha ? "Saldos indisponíveis" : `${preenchidos} de ${LINHAS_SALDO.length} preenchidos`;
}

function desenharListaSaldo(iso) {
  const lista = $("saldo-lista");
  const linhas = LINHAS_SALDO.filter((l) => linhaCasaComBusca(l, estado.saldoBusca) && (!estado.saldoSoVazios || saldoDe(iso, l.id) == null));
  lista.innerHTML = linhas.length ? linhas.map((l) => htmlLinhaSaldo(l, iso)).join("")
    : `<div class="saldo-vazio-lista">${estado.saldoBusca.trim() ? "Nenhuma conta encontrada para esta busca." : "Todos os saldos deste dia estão preenchidos."}</div>`;
}

/** Faixa de datas das abas Saldo do Dia ("saldo") e Fluxo de Transferência ("transf"): a mesma janela da aba Fluxo de Caixa. */
function desenharFaixaDatas(aba) {
  const isos = [...estado.datas.keys()].sort();
  const nav = $(`${aba}-datas-nav`), ant = $(`${aba}-ant`), prox = $(`${aba}-prox`);
  nav.classList.toggle("oculto", isos.length <= 1);
  if (isos.length <= 1) { $(`${aba}-datas`).innerHTML = ""; return; }
  const maxInicio = Math.max(0, isos.length - visiveis());
  const pos = isos.indexOf(estado.atual);
  let ini = Math.min(Math.max(0, estado.inicioDatas), maxInicio);
  if (pos >= 0 && (pos < ini || pos >= ini + visiveis())) ini = Math.min(maxInicio, Math.max(0, pos - visiveis() + 1));
  estado.inicioDatas = ini;
  $(`${aba}-datas`).innerHTML = isos.slice(ini, ini + visiveis()).map(botaoData).join("");
  ant.disabled = ini === 0; ant.classList.toggle("oculto", isos.length <= visiveis());
  prox.disabled = ini >= maxInicio; prox.classList.toggle("oculto", isos.length <= visiveis());
}

function desenharSaldo() {
  if (!$("aba-saldo")) return;   // defensivo: na publicação o JS vai ao ar antes do HTML
  const reg = estado.atual && estado.datas.get(estado.atual);
  const iso = reg ? reg.iso : null;
  $("saldo-sem-dia").classList.toggle("oculto", !!iso);
  $("saldo-corpo").classList.toggle("oculto", !iso);
  if (!iso) {
    $("saldo-titulo").textContent = "Saldo do dia";
    $("saldo-total").textContent = ""; $("saldo-contagem").textContent = ""; $("saldo-info").textContent = "";
    $("saldo-datas-nav").classList.add("oculto");
    return;
  }
  $("saldo-titulo").textContent = `Saldo em ${rotuloIso(iso)}`;
  $("saldo-info").textContent = `Fluxo importado neste dia: ${plural((reg.empresas || []).length, "empresa", "empresas")}. ` +
    `Aqui aparecem sempre as ${new Set(LINHAS_SALDO.map((l) => l.empresa)).size} empresas e as ${LINHAS_SALDO.length} contas da planilha de referência.`;
  movimentoSaldo = movimentoDaData(iso);
  if (!movimentoSaldo.detalhado) $("saldo-info").textContent += " Com o relatório de débito do dia importado, cada conta mostra também as saídas, as entradas do grupo e como fecha.";
  desenharFaixaDatas("saldo");
  atualizarResumoSaldo(iso);
  desenharListaSaldo(iso);
}

/* ------------------------------------------------------------ Fluxo de Transferência (24/12/2026) */
const reais = (c) => moeda(c / 100);
const SITUACAO_TRANSF = {
  semSaldo: ["Falta o saldo", "atencao"], falta: ["Descoberto", "ruim"], recebe: ["Recebe", "azul"], envia: ["Envia", "neutra"],
  repassa: ["Recebe e repassa", "azul"], ok: ["Coberta", "ok"], semSaida: ["Sem saída", "neutra"],
};

/* Quadro de lançamento (31/12/2026, pedido do Rocha): o olho de cada transferência abre os dados para lançá-la no sistema.
 * Um quadro aberto por vez. A escolha (histórico e competente) é de cada transferência e data, só na memória da página. */
const quadro = { cadastro: null, erro: "", aberto: null, escolhas: new Map() };
const ICONE_OLHO = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" ' +
  'stroke-linejoin="round" aria-hidden="true"><path d="M2 12s3.6-6.5 10-6.5S22 12 22 12s-3.6 6.5-10 6.5S2 12 2 12z"/><circle cx="12" cy="12" r="2.8"/></svg>';
const ICONE_COPIAR = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" ' +
  'stroke-linejoin="round" aria-hidden="true"><rect x="9" y="9" width="11" height="11" rx="2"/><path d="M5 15V6a2 2 0 012-2h9"/></svg>';
/** "MOMENTUM Itaú 12345-6" */
const nomeDaConta = (id) => { const l = linhaSaldo(id); return [NOMES[codigoDaLinha(id)], l.banco, l.conta].filter(Boolean).join(" "); };
const chaveQuadro = (iso, t) => `${iso}|${t.de}>${t.para}`;

async function carregarCadastroTransf() {
  const r = await servidor(`config_noctus?select=valor&chave=eq.${CHAVE_CADASTRO}`, { cache: "no-store" });
  const c = (await r.json())?.[0]?.valor;
  if (!cadastroValido(c)) throw new Error("cadastro de transferências ausente ou incompleto");
  quadro.cadastro = c; quadro.erro = "";
}

/** Campo do quadro com botão de copiar. valor "" → traço, sem copiar. */
function campoQuadro(rotulo, valor, origem = "", classe = "") {
  return `<div class="quadro-campo ${classe}"><dt>${esc(rotulo)}</dt><dd${origem ? ` title="Planilha: ${esc(origem)}"` : ""}><span>${esc(valor || "—")}</span>` +
    (valor ? `<button type="button" class="quadro-copiar" data-copiar="${esc(valor)}" aria-label="Copiar ${esc(rotulo)}" title="Copiar">${ICONE_COPIAR}</button>` : "") + `</dd></div>`;
}
function htmlQuadro(t, chave) {
  const abre = `<div class="quadro" id="quadro-lanc" role="region" aria-label="Dados para lançamento: ${esc(nomeDaConta(t.de))} para ${esc(nomeDaConta(t.para))}">`;
  if (!quadro.cadastro) return `${abre}<p class="quadro-aviso">${esc(quadro.erro || "Carregando os dados do lançamento…")}</p></div>`;
  const semDados = `${abre}<p class="quadro-aviso">A planilha não tem conta ou histórico para ${esc(nomeDaConta(t.de))} → ${esc(nomeDaConta(t.para))}. Consulte antes de lançar.</p></div>`;
  const escolha = quadro.escolhas.get(chave);
  const campoCompetente = (codigo) => `<div class="quadro-campo"><dt><label for="quadro-competente">Competente</label></dt><dd><select id="quadro-competente" data-escolha="competente"><option value="">Selecione</option>${quadro.cadastro.competentes.map((c) =>
      `<option value="${esc(c.codigo)}"${c.codigo === codigo ? " selected" : ""}>${esc(c.nome)} (${esc(c.codigo)})</option>`).join("")}</select></dd></div>` + campoQuadro("Código do competente", codigo);
  if (t.interna) {   // 31/12/2026: entre contas da mesma empresa não há conta interempresa
    const i = montarQuadroInterno(quadro.cadastro, t.de, t.para, escolha);
    return !i ? semDados : `${abre}<section class="quadro-unico"><h4>Entre contas da ${esc(NOMES[codigoDaLinha(t.de)])}</h4><dl>` +
      campoQuadro("Conta banco de origem", i.origem) + campoQuadro("Conta banco de destino", i.destino) + campoQuadro("Histórico", i.historico, "", "quadro-largo") +
      campoQuadro("Valor", reais(t.valor)) + campoQuadro("Poder", i.poder) + campoCompetente(i.competente) + campoQuadro("Título da RLC", i.titulo, "", "quadro-largo") + `</dl></section></div>`;
  }
  const q = montarQuadro(quadro.cadastro, codigoDaLinha(t.de), codigoDaLinha(t.para), escolha, { de: linhaSaldo(t.de).banco, para: linhaSaldo(t.para).banco });
  if (!q) return semDados;
  const historico = q.historicos.length > 1
    ? `<div class="quadro-campo quadro-largo"><dt><label for="quadro-historico">Histórico (escolha o banco)</label></dt><dd><select id="quadro-historico" data-escolha="opcao">${q.historicos.map((h, i) =>
        `<option value="${i}"${i === q.indice ? " selected" : ""}>${esc(h)}</option>`).join("")}</select>` +
      `<button type="button" class="quadro-copiar" data-copiar="${esc(q.primeiro.historico)}" aria-label="Copiar Histórico" title="Copiar">${ICONE_COPIAR}</button></dd></div>`
    : campoQuadro("Histórico", q.primeiro.historico, "", "quadro-largo");
  const p = q.primeiro, s = q.segundo;
  return `${abre}<section><h4>Primeiro lançamento</h4><dl>` +
    campoQuadro("Conta Interempresa", p.conta, p.origem) + campoQuadro("Valor", reais(t.valor)) + historico +
    campoCompetente(p.competente) + campoQuadro("Poder", p.poder) + `</dl></section>` +
    `<section><h4>Segundo lançamento</h4><dl>` + campoQuadro("2ª Conta Interempresa", s.conta, s.origem) +
    campoQuadro("Competente", s.competente) + campoQuadro("Poder", s.poder) + campoQuadro("Título da RLC", s.titulo, "", "quadro-largo") + `</dl></section></div>`;
}

async function copiarDoQuadro(b) {
  try {
    await navigator.clipboard.writeText(b.dataset.copiar);
    b.classList.add("copiado"); b.title = "Copiado";
    setTimeout(() => { b.classList.remove("copiado"); b.title = "Copiar"; }, 1500);
  } catch {   // navegador sem permissão de copiar: deixa o texto selecionado para o Ctrl+C
    const alvo = b.parentElement.querySelector("span");
    if (alvo) getSelection()?.selectAllChildren(alvo);
  }
}
/** Cliques e escolhas do quadro. Redesenha a aba e devolve o foco ao controle usado. */
function ligarQuadro() {
  const aba = $("aba-transf");
  const redesenhar = (foco) => { desenharTransf(); aba.querySelector(foco)?.focus({ preventScroll: true }); };
  aba.addEventListener("click", (ev) => {
    const copiar = ev.target.closest(".quadro-copiar");
    if (copiar) { copiarDoQuadro(copiar); return; }
    const olho = ev.target.closest(".transf-olho");
    if (!olho) return;
    const chave = olho.dataset.chave;
    quadro.aberto = quadro.aberto === chave ? null : chave;
    redesenhar(`.transf-olho[data-chave="${chave}"]`);
    if (quadro.aberto && !quadro.cadastro && quadro.erro) {   // falhou ao abrir a página: tenta de novo
      quadro.erro = ""; desenharTransf(); iniciarQuadro();
    }
  });
  aba.addEventListener("change", (ev) => {
    const campo = ev.target.dataset?.escolha;
    if (!campo || !quadro.aberto) return;
    const valor = campo === "opcao" ? Number(ev.target.value) : ev.target.value;
    quadro.escolhas.set(quadro.aberto, { ...quadro.escolhas.get(quadro.aberto), [campo]: valor });
    redesenhar(`#${ev.target.id}`);
  });
  aba.addEventListener("keydown", (ev) => {
    if (ev.key !== "Escape" || !quadro.aberto || !ev.target.closest(".transf-item")) return;
    const chave = quadro.aberto; quadro.aberto = null;
    redesenhar(`.transf-olho[data-chave="${chave}"]`);
  });
}
function iniciarQuadro() {
  return carregarCadastroTransf().catch((e) => {
    quadro.erro = msgErro(e, "Não consegui carregar os dados do lançamento", "Feche e abra o quadro para tentar de novo.");
  }).then(() => { if (quadro.aberto) desenharTransf(); });
}

/** Saídas do fluxo × saldos do dia → transferências a programar. Só lê o que as outras duas abas já têm. */
function desenharTransf() {
  if (!$("aba-transf") || estado.aba !== "transf") return;   // defensivo: na publicação o JS vai ao ar antes do HTML
  const por = (id, t) => { $(id).textContent = t; };
  const reg = estado.atual && estado.datas.get(estado.atual);
  desenharFaixaDatas("transf");
  $("transf-msg").innerHTML = "";
  if (!reg || estado.saldoFalha) {
    por("transf-titulo", reg ? `Transferências em ${rotuloIso(reg.iso)}` : "Transferências");
    por("transf-total", ""); por("transf-contagem", ""); por("transf-info", "");
    $("transf-corpo").innerHTML = `<p class="saldo-sem-dia">${reg
      ? "Não consegui carregar os saldos do dia, então não dá para calcular as transferências. Atualize a página para tentar de novo."
      : "Importe o relatório de fluxo de caixa para abrir um dia."}</p>`;
    return;
  }
  const deb = estado.debitos.get(reg.iso) || null;
  const { posicoes, desconhecidas, detalhado, reservas, foraDaAba } = montarPosicoes(reg.empresas, (id) => saldoDe(reg.iso, id), deb,
    estado.lancFalha ? [] : lancamentosDaData(reg.iso));
  const r = planejar(posicoes);
  const descobertas = r.posicoes.filter((p) => p.situacao === "falta");
  por("transf-titulo", `Transferências em ${rotuloIso(reg.iso)}`);
  por("transf-total", `R$ ${reais(r.total)}`);
  por("transf-contagem", r.transferencias.length ? plural(r.transferencias.length, "transferência", "transferências") : "Nenhuma transferência");
  const hora = reg.atualizado_em ? new Date(reg.atualizado_em).toLocaleString("pt-BR", { day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit" }).replace(",", " às") : "";
  por("transf-info", "Valores para cada conta fechar o dia entre R$ 1.000 e R$ 2.000." + (hora ? ` Fluxo importado em ${hora}.` : ""));

  const avisos = [];
  const aviso = (tipo, html) => avisos.push(`<div class="alerta ${tipo}" role="status"><span class="alerta__texto">${html}</span></div>`);
  if (!detalhado) {
    aviso("", `<b>Sem a divisão por conta.</b> ${deb ? "O relatório de débito deste dia foi importado antes desta função" : "Falta o relatório de débito deste dia"}, ` +
      `então as saídas foram todas para a conta principal de cada empresa. ${deb ? "Importe-o de novo" : "Importe-o"} em Fluxo de Caixa antes de programar.`);
  } else if (reservas.length) {
    aviso("", `Parte do fluxo não tem conta no relatório de débito e foi considerada na conta principal: ${reservas.map((x) => `${esc(NOMES[x.codigo])} R$ ${reais(x.valor)}`).join(", ")}.`);
  }
  if (foraDaAba.length) aviso("erro", `Débito em conta que não está no Saldo do Dia, fora deste cálculo: ${foraDaAba.map((x) =>
    `${esc([NOMES[x.codigo], x.banco, x.conta].filter(Boolean).join(" "))} (R$ ${reais(x.valor)})`).join(", ")}.`);
  if (r.semSaldo.length) {
    aviso("", `<b>Relação incompleta.</b> Falta informar o saldo de ${esc(listaE(r.semSaldo))}. ` +
      `<button type="button" class="transf-ir-saldo">Preencher saldos</button>`);
  }
  if (descobertas.length) {
    aviso("erro", `<b>Sem cobertura:</b> ${descobertas.map((p) => `${esc(nomeDaConta(p.id))} (faltam R$ ${reais(p.falta)})`).join(", ")}. ` +
      "As contas que podem enviar para ela, com saldo informado, não têm sobra suficiente.");
  }
  if (desconhecidas.length) aviso("erro", `Fora da conta, por não estar na tabela de empresas: ${esc(listaE(desconhecidas))}.`);
  $("transf-msg").innerHTML = avisos.join("");

  const nome = (c) => esc(NOMES[c]);
  const curto = (id) => `${NOMES[codigoDaLinha(id)]} ${linhaSaldo(id).banco}`;
  const lado = (id) => `<span class="transf-lado"><b>${nome(codigoDaLinha(id))}</b><small>${esc([linhaSaldo(id).banco, linhaSaldo(id).conta].filter(Boolean).join(" "))}</small></span>`;
  const posDe = new Map(r.posicoes.map((p) => [p.id, p]));
  const motivo = (t) => {
    const p = posDe.get(t.para), partes = [];
    if (p && p.antes != null && p.recebe && p.situacao !== "repassa") {
      partes.push(`${esc(curto(t.para))}: saldo ${reais(p.saldo)}${p.entrada ? `, entradas ${reais(p.entrada)}` : ""}, saídas ${reais(p.saida)}, fecha com <b>${reais(p.final)}</b>`);
    } else {
      const destinos = r.transferencias.filter((o) => o.de === t.para).map((o) => curto(o.para));
      partes.push(`${esc(curto(t.para))} repassa para ${esc(listaE(destinos))}` + (p && p.final != null ? ` e fecha com <b>${reais(p.final)}</b>` : ""));
    }
    if (t.repasse) partes.push(`<span class="transf-depois">Programe depois da ${esc(listaE(t.depoisDe.map(String)))}</span>`);
    return partes.join(" ");
  };
  const lista = r.transferencias.length
    ? `<ol class="transf-lista">${r.transferencias.map((t) => { const chave = chaveQuadro(reg.iso, t), aberto = quadro.aberto === chave; return `<li class="transf-item"><span class="transf-n">${t.n}</span>` +
        `<span class="transf-rota">${lado(t.de)}<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" role="img" aria-label="para"><path d="M4 12h15M13 6l6 6-6 6"/></svg>${lado(t.para)}${t.interna ? '<span class="transf-selo neutra">Mesma empresa</span>' : ""}</span>` +
        `<span class="transf-valor">R$ ${reais(t.valor)}</span>` +
        `<button type="button" class="transf-olho" data-chave="${esc(chave)}" aria-expanded="${aberto}"${aberto ? ' aria-controls="quadro-lanc"' : ""} title="${aberto ? "Fechar" : "Ver"} dados do lançamento" aria-label="Dados do lançamento: ${esc(nomeDaConta(t.de))} para ${esc(nomeDaConta(t.para))}">${ICONE_OLHO}</button>` +
        `<span class="transf-motivo">${motivo(t)}</span>${aberto ? htmlQuadro(t, chave) : ""}</li>`; }).join("")}</ol>`
    : `<p class="transf-vazio">${r.semSaldo.length ? "Preencha os saldos do dia para ver as transferências." : descobertas.length ? "Nenhuma transferência possível com os saldos informados." : "Os saldos cobrem as saídas do dia. Nada a transferir."}</p>`;

  const v = (c, classe = "") => `<td class="${classe}${c != null && c < 0 ? " neg" : ""}">${c == null ? "—" : c === 0 ? "-" : reais(c)}</td>`;
  const linhas = r.posicoes.map((p) => {
    const [texto, cor] = SITUACAO_TRANSF[p.situacao];
    return `<tr><th scope="row">${esc(p.nome)}<span class="transf-contas">${esc([p.banco, p.conta].filter(Boolean).join(" "))}</span></th>${v(p.saldo)}${v(p.entrada)}${v(p.saida)}${v(p.antes)}${v(p.recebe, "pos")}${v(p.envia)}` +
      `${v(p.final, "forte")}<td><span class="transf-selo ${cor}">${texto}</span></td></tr>`;
  }).join("");
  $("transf-corpo").innerHTML = `<h3 class="transf-sub">A programar, nesta ordem</h3>${lista}` +
    `<h3 class="transf-sub">Posição por conta</h3><div class="transf-rolagem" tabindex="0" role="region" aria-label="Posição por conta"><table class="transf-tabela">` +
    `<thead><tr><th scope="col">Conta</th><th scope="col">Saldo</th><th scope="col">Entradas</th><th scope="col">Saídas</th><th scope="col">Sem transferir</th><th scope="col">Recebe</th><th scope="col">Envia</th><th scope="col">Fecha o dia</th><th scope="col">Situação</th></tr></thead>` +
    `<tbody>${linhas}</tbody></table></div>` +
    `<details class="transf-conversa"><summary>Quem pode transferir para quem</summary><dl>${ORDEM.map((c) =>
      `<div><dt>${nome(c)}</dt><dd>${CONVERSA[c].map(nome).join(", ")}</dd></div>`).join("")}</dl></details>`;
}

const ABAS = ["fluxo", "saldo", "transf"];
/** Troca de aba. Ao voltar para o Fluxo de Caixa a tela é redesenhada (as medidas das colunas só valem com a aba visível). */
function trocarAba(nome) {
  if (!ABAS.includes(nome) || !$(`aba-${nome}`)) return;
  estado.aba = nome;
  for (const n of ABAS) {
    if (!$(`aba-${n}`)) continue;
    $(`aba-${n}`).classList.toggle("oculto", n !== nome);
    $(`aba-btn-${n}`).setAttribute("aria-selected", String(n === nome));
    $(`aba-btn-${n}`).tabIndex = n === nome ? 0 : -1;
  }
  if (nome === "fluxo") { desenhar(); return; }
  if ($("lanc-dialogo")) abrirDialogo(false);
  fecharDetalhe();
  if (nome === "saldo") desenharSaldo(); else desenharTransf();
}

async function salvarDebito(deb, arquivo) {
  const token = await tokenServidor();
  const uid = token && idDoToken(token);
  if (!uid) throw new Error("sem-login");
  const r = await servidor(`${TABELA_DEBITO}?on_conflict=auth_user_id,data_relatorio`, {
    method: "POST",
    headers: { Prefer: "resolution=merge-duplicates,return=representation" },
    body: JSON.stringify([{ auth_user_id: uid, data_relatorio: deb.iso, empresas: deb.empresas,
      arquivo: String(arquivo || "").slice(0, 200) }]),
  });
  return r.json();
}

async function salvar(datas, arquivo) {
  const token = await tokenServidor();
  const uid = token && idDoToken(token);
  if (!uid) throw new Error("sem-login");
  const corpo = datas.map((d) => ({ auth_user_id: uid, data_relatorio: d.iso, empresas: d.empresas,
    arquivo: String(arquivo || "").slice(0, 200) }));
  const r = await servidor(`${TABELA}?on_conflict=auth_user_id,data_relatorio`, {
    method: "POST",
    headers: { Prefer: "resolution=merge-duplicates,return=representation" },
    body: JSON.stringify(corpo),
  });
  return r.json();
}

/* ------------------------------------------------------------ leitura do Excel */
async function carregarSheetJS() {
  if (window.XLSX) return;
  const origens = [
    "../conferencia/vendor/xlsx.full.min.js",
    "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js",
  ];
  for (const src of origens) {
    try {
      await new Promise((ok, falha) => {
        const s = document.createElement("script");
        s.src = src; s.onload = ok; s.onerror = () => falha(new Error(src));
        document.head.appendChild(s);
      });
      if (window.XLSX) return;
    } catch { /* tenta a próxima origem */ }
  }
  throw new Error(`biblioteca SheetJS não carregou (${origens.join(" | ")})`);
}

async function importar(arquivo) {
  const msg = $("upload-msg");
  const solta = $("solta");
  const nome = String(arquivo?.name || "");
  if (!/\.(xlsx|xls)$/i.test(nome)) {
    msg.innerHTML = alerta("erro", "Envie o relatório em Excel (.xlsx): fluxo de caixa ou débito em conta.");
    return;
  }
  if (arquivo.size > TAMANHO_MAXIMO) {
    msg.innerHTML = alerta("erro", "O arquivo passa de 10 MB, muito maior que os relatórios do Controle Bancário. Confira se escolheu o arquivo certo.");
    return;
  }

  solta.classList.add("lendo");
  msg.innerHTML = `<p class="sub">Lendo o relatório…</p>`;
  let resultado;
  try {
    await carregarSheetJS();
    const buffer = await arquivo.arrayBuffer();
    const linhas = linhasDoExcel(window.XLSX, buffer);
    if (ehRelatorioDebito(linhas)) {
      const deb = lerDebito(window.XLSX, buffer);
      return await importarDebito(deb, nome);
    }
    resultado = lerFluxoCaixa(linhas);
  } catch (e) {
    solta.classList.remove("lendo");
    msg.innerHTML = alerta("erro", esc(msgErro(e, "Não consegui ler o relatório", MSG_FALHA_GERAL)));
    return;
  }

  const jaExistiam = resultado.datas.filter((d) => estado.datas.has(d.iso) && !estado.datas.get(d.iso).naoSalvo);
  let erroSalvar = null;
  try {
    const salvos = await salvar(resultado.datas, nome);
    for (const l of salvos) {
      estado.datas.set(l.data_relatorio, { iso: l.data_relatorio, empresas: comNomes(l.empresas), arquivo: l.arquivo,
        atualizado_em: l.atualizado_em });
    }
  } catch (e) {
    erroSalvar = e;
    for (const d of resultado.datas) {
      estado.datas.set(d.iso, { iso: d.iso, empresas: comNomes(d.empresas), arquivo: nome, atualizado_em: null, naoSalvo: true });
    }
  }
  solta.classList.remove("lendo");
  estado.atual = resultado.datas[0].iso;
  desenhar();

  if (erroSalvar) {
    msg.innerHTML = alerta("erro", esc(msgErro(erroSalvar, "O relatório foi lido, mas não consegui salvá-lo no servidor")));
    return;
  }
  const ds = resultado.datas;
  let texto;
  if (ds.length === 1) {
    const d = ds[0];
    const verbo = jaExistiam.length ? "atualizado" : "importado";
    texto = `Relatório de ${d.rotulo} ${verbo}: ${plural(d.empresas.length, "empresa com saída", "empresas com saídas")}.`;
  } else {
    texto = `Relatório importado: ${ds.length} datas (${listaE(ds.map((d) => d.rotulo))}).`;
    if (jaExistiam.length) texto += ` ${listaE(jaExistiam.map((d) => d.rotulo))} já ${jaExistiam.length === 1 ? "existia e foi atualizada" : "existiam e foram atualizadas"}.`;
  }
  msg.innerHTML = alerta("ok", esc(texto));
}

/** Grava o relatório de débito já lido e mostra a comparação da mesma data. */
async function importarDebito(deb, nome) {
  const msg = $("upload-msg");
  const jaExistia = estado.debitos.has(deb.iso) && !estado.debitos.get(deb.iso).naoSalvo;
  let erroSalvar = null;
  try {
    const salvos = await salvarDebito(deb, nome);
    const l = salvos[0];
    estado.debitos.set(l.data_relatorio, { iso: l.data_relatorio, empresas: comNomes(l.empresas), arquivo: l.arquivo, atualizado_em: l.atualizado_em });
  } catch (e) {
    erroSalvar = e;
    estado.debitos.set(deb.iso, { iso: deb.iso, empresas: deb.empresas, arquivo: nome, naoSalvo: true });
  }
  $("solta").classList.remove("lendo");
  const temFluxo = estado.datas.has(deb.iso);
  if (temFluxo) estado.atual = deb.iso;
  desenhar();

  if (erroSalvar) {
    msg.innerHTML = alerta("erro", esc(msgErro(erroSalvar, "O relatório de débito foi lido, mas não consegui salvá-lo no servidor")));
    return;
  }
  const empresas = deb.empresas.filter((e) => e.codigo);
  let texto = `Relatório de débito de ${deb.rotulo} ${jaExistia ? "atualizado" : "importado"}: ` +
    `${plural(empresas.length, "empresa", "empresas")}, total R$ ${moeda(deb.total)}.`;
  if (!temFluxo) texto += ` Ainda não há fluxo de caixa de ${deb.rotulo}; a comparação aparece quando ele for importado.`;
  msg.innerHTML = alerta("ok", esc(texto));
}

/* ------------------------------------------------------------ tela */
/** Anda a faixa de datas sem trocar a data aberta. */
function botaoData(iso) {
  const longo = rotuloIso(iso);
  return `<button type="button" class="data-btn" data-iso="${esc(iso)}" aria-pressed="${iso === estado.atual}" ` +
    `aria-label="${esc(longo)}">${esc(longo)}</button>`;
}
function desenharDatasSemMudar() {
  const isos = [...estado.datas.keys()].sort();
  const maxInicio = Math.max(0, isos.length - visiveis());
  const ini = Math.min(Math.max(0, estado.inicioDatas), maxInicio);
  estado.inicioDatas = ini;
  $("datas").innerHTML = isos.slice(ini, ini + visiveis()).map((iso) =>
    botaoData(iso)
  ).join("");
  $("datas-ant").disabled = ini === 0;
  $("datas-prox").disabled = ini >= maxInicio;
}

function desenhar() {
  const cartao = $("cartao-tabela");
  if (!estado.atual || !estado.datas.has(estado.atual)) {
    cartao.classList.add("oculto");
    $("cartao-resumo")?.classList.add("oculto");
    $("validacao")?.classList.add("oculto");
    $("painel-lanc")?.classList.add("oculto");
    desenharSaldo(); desenharTransf();
    return;
  }
  cartao.classList.remove("oculto");
  if (estado.detalhe != null && estado.detalheIso !== estado.atual) { estado.detalhe = null; estado.confirmaExcluir = null; }

  // escolha da data: só aparece quando há mais de uma
  const isos = [...estado.datas.keys()].sort();
  const caixaDatas = $("datas");
  const navDatas = $("datas-nav") || caixaDatas;   // defensivo: HTML antigo não tem a faixa com setas
  if (isos.length > 1) {
    navDatas.classList.remove("oculto");
    // janela de no máximo 5 datas; a data aberta sempre fica dentro da janela
    const maxInicio = Math.max(0, isos.length - visiveis());
    const posAtual = isos.indexOf(estado.atual);
    let ini = Math.min(Math.max(0, estado.inicioDatas), maxInicio);
    if (posAtual >= 0 && (posAtual < ini || posAtual >= ini + visiveis())) ini = Math.min(maxInicio, Math.max(0, posAtual - visiveis() + 1));
    estado.inicioDatas = ini;
    caixaDatas.innerHTML = isos.slice(ini, ini + visiveis()).map((iso) =>
      botaoData(iso)
    ).join("");
    const ant = $("datas-ant"), prox = $("datas-prox");
    if (ant) { ant.disabled = ini === 0; ant.classList.toggle("oculto", isos.length <= visiveis()); }
    if (prox) { prox.disabled = ini >= maxInicio; prox.classList.toggle("oculto", isos.length <= visiveis()); }
  } else {
    navDatas.classList.add("oculto");
    caixaDatas.innerHTML = "";
  }

  const reg = estado.datas.get(estado.atual);
  const empresas = reg.empresas || [];
  const total = Math.round(empresas.reduce((s, e) => s + Number(e.saidas || 0), 0) * 100) / 100;
  // defensivo: na publicação o JS vai ao ar antes do HTML que tem esses campos
  const por = (id, texto) => { const el = $(id); if (el) el.textContent = texto; };
  por("tabela-titulo", `Saídas em ${rotuloIso(reg.iso)}`);
  $("tabela-total").innerHTML = empresas.length
    ? `<button type="button" class="ver-contas" data-empresa="" aria-haspopup="dialog" title="Ver todas as empresas por banco e conta" aria-label="Total: R$ ${esc(moeda(total))}. Ver todas as empresas por banco e conta">R$ ${esc(moeda(total))}</button>`
    : `R$ ${esc(moeda(total))}`;
  por("tabela-qtd", empresas.length ? plural(empresas.length, "empresa", "empresas") : "Nenhuma empresa");
  $("tabela-aviso").innerHTML = reg.naoSalvo
    ? alerta("erro", "Esta data ainda não foi salva no servidor. Importe o relatório de novo quando a comunicação voltar.")
    : "";
  $("tabela-corpo").innerHTML = empresas.length
    ? empresas.map((e) => `<tr><td>${esc(e.empresa)}</td><td class="saidas"><button type="button" class="ver-contas" data-empresa="${esc(e.empresa)}" aria-haspopup="dialog" title="Ver por banco e conta" aria-label="${esc(e.empresa)}: R$ ${esc(moeda(e.saidas))}. Ver por banco e conta">${esc(moeda(e.saidas))}</button></td></tr>`).join("")
    : `<tr><td colspan="2" class="vazio">Nenhuma empresa com saída em ${esc(rotuloIso(reg.iso))}.</td></tr>`;
  // as medidas da tabela resumo só valem com a aba Fluxo de Caixa visível; ao voltar para ela, trocarAba() redesenha
  if (estado.aba === "fluxo") desenharResumo(reg);
  desenharSaldo(); desenharTransf();
}

/* ------------------------------------------------------------ composição por conta (31/12/2026) */
const htmlConta = (c) => (c.conta ? `${esc(c.banco)} — <span class="comp-conta">Conta ${esc(c.conta)}</span>` : esc(c.banco));
const codigoFluxo = (e) => empresasPorCodigo([e]).empresas[0]?.codigo ?? null;

/** Linhas da composição de uma empresa: contas, depois o que o relatório de débito não localizou, e o total. */
function htmlComposicao(codigo, comp) {
  const linha = (rotulo, valor, classe = "", nota = "") => `<tr class="${classe}"><td>${rotulo}${nota ? `<span class="comp-nota">${nota}</span>` : ""}</td><td class="saidas">${esc(moeda(valor))}</td></tr>`;
  const notas = { semConta: "Está no fluxo, mas não no relatório de débito nem nos lançamentos.",
                  "semConta-": "Já está no relatório de débito, mas não no fluxo importado.", desconsiderados: "Lançamento sem conta.", numerarios: "Lançamento sem conta.", compromissos: "Lançamento sem conta." };
  return comp.contas.map((c) => linha(htmlConta(c), c.valor, "",
      c.codigo != null && c.codigo !== codigo && NOMES[c.codigo] ? `Conta da ${esc(NOMES[c.codigo])}` : "")).join("") +
    comp.outros.map((o) => linha(esc(o.nome), o.valor, "comp-outros", notas[o.id === "semConta" && o.valor < 0 ? "semConta-" : o.id])).join("") +
    linha("Total", comp.total, "comp-total");
}
function htmlMovimentos(codigo, movs) {
  if (!movs.length) return "";
  const lado = (x) => `${x.codigo !== codigo && NOMES[x.codigo] ? `${NOMES[x.codigo]} ` : ""}${x.banco} ${x.conta}`;
  const grupos = [["Entre contas da própria empresa", (m) => m.mesmaEmpresa], ["Saídas para outras empresas", (m) => !m.mesmaEmpresa && !m.entrada],
                  ["Entradas de outras empresas", (m) => m.entrada]];
  return `<h3 class="comp-sub">Movimento entre contas do grupo</h3><p class="comp-info">Já está no relatório de débito. As saídas fazem parte do total acima; as entradas, não.</p>` +
    grupos.map(([titulo, filtro]) => {
      const xs = movs.filter(filtro);
      return xs.length ? `<table class="comp-tabela"><thead><tr><th scope="col">${titulo}</th><th scope="col" class="saidas">Valor (R$)</th></tr></thead><tbody>${xs.map((m) =>
        `<tr><td>${esc(lado(m.de))} → ${esc(lado(m.para))}<span class="comp-nota">${m.tipo === "transferencia" ? "Transferência" : "Pagamento"}${m.qtd > 1 ? ` · ${m.qtd} solicitações` : ""}</span></td>` +
        `<td class="saidas">${esc(moeda(m.valor))}</td></tr>`).join("")}</tbody></table>` : "";
    }).join("");
}
/** Abre o quadro da empresa clicada ("" = todas, uma tabela por empresa). */
function abrirComposicao(empresa) {
  const reg = estado.atual && estado.datas.get(estado.atual), dlg = $("comp-dialogo");
  if (!reg || !dlg) return;
  const data = rotuloIso(reg.iso), deb = estado.debitos.get(reg.iso) || null;
  const todas = reg.empresas || [], alvo = empresa ? todas.filter((e) => e.empresa === empresa) : todas;
  const vistos = new Set(), blocos = [];
  for (const e of alvo) {
    const codigo = codigoFluxo(e);
    if (codigo && vistos.has(codigo)) continue;
    vistos.add(codigo);
    // mesma empresa em duas colunas do fluxo (unidades): o débito não separa unidade, então a composição é da empresa inteira
    const irmas = codigo ? todas.filter((x) => codigoFluxo(x) === codigo) : [e];
    const nome = irmas.length > 1 ? `${NOMES[codigo]} (todas as unidades)` : e.empresa;
    blocos.push({ codigo, nome, comp: comporEmpresa(codigo, irmas.reduce((s, x) => s + Number(x.saidas || 0), 0), deb, estado.lancFalha ? [] : lancamentosDaData(reg.iso)) });
  }
  const um = !!empresa && blocos.length === 1;
  $("comp-titulo").textContent = um ? blocos[0].nome : "Todas as empresas";
  $("comp-data").textContent = `Saídas em ${data}, por banco e conta`;
  let html = "";
  if (!deb) html += `<p class="comp-aviso">Importe o relatório de débito de ${esc(data)}. É ele que informa de qual conta sai cada valor; o fluxo de caixa só traz o total da empresa.</p>`;
  else if (!temContas(deb)) html += `<p class="comp-aviso">O relatório de débito de ${esc(data)} foi importado antes desta função. Importe-o de novo para ver a divisão por conta.</p>`;
  else {
    if (estado.lancFalha) html += `<p class="comp-aviso">Os lançamentos não carregaram, então a parte deles aparece como "Sem conta identificada".</p>`;
    html += blocos.map((b) => (um ? "" : `<h3 class="comp-sub">${esc(b.nome)}</h3>`) +
      `<table class="comp-tabela"><thead><tr><th scope="col">Banco / Conta</th><th scope="col" class="saidas">Valor (R$)</th></tr></thead><tbody>${htmlComposicao(b.codigo, b.comp)}</tbody></table>`).join("");
    if (um) html += htmlMovimentos(blocos[0].codigo, movimentosDoGrupo(blocos[0].codigo, deb));
    else html += `<p class="comp-geral"><span>Total do dia</span><span>${esc(moeda(blocos.reduce((s, b) => s + Math.round(b.comp.total * 100), 0) / 100))}</span></p>`;
  }
  $("comp-corpo").innerHTML = html;
  $("comp-corpo").scrollTop = 0;
  dlg.showModal();
}

/** Exportar para Excel: gera o .xlsx da tabela resumo da data aberta (exportar.js) e baixa no navegador. */
function exportarResumo() {
  const reg = estado.atual && estado.datas.get(estado.atual);
  const deb = reg && estado.debitos.get(reg.iso);
  if (!reg || !deb) return;
  try {
    const res = montarResumo(reg.empresas || [], deb);
    // "NOME · n" no cabeçalho, igual à tela: quantidade de lançamentos de cada empresa na data
    const lancPor = porEmpresa(lancamentosDaData(reg.iso));
    const lanc = res.cols.map((c) => (c.codigo != null ? (lancPor.get(String(c.codigo)) || []).length : 0));
    const bytes = gerarXlsxResumo({ iso: reg.iso, rotulo: rotuloIso(reg.iso), cols: res.cols, total: res.total, avisos: res.avisos, lanc,
      arquivoFluxo: reg.arquivo, arquivoDebito: deb.arquivo });
    const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = nomeArquivoResumo(reg.iso);
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  } catch (e) {
    $("resumo-aviso").insertAdjacentHTML("afterbegin", alerta("erro", esc(msgErro(e, "Não consegui gerar o Excel da tabela resumo"))));
  }
}

/** Tabela resumo (modelo B): Fluxo × Relatório de débito da data aberta. */
function desenharResumo(reg, colMinima = 0) {
  const cartao = $("cartao-resumo");
  if (!cartao) return;   // defensivo: na publicação o JS vai ao ar antes do HTML
  cartao.classList.remove("oculto");
  const deb = estado.debitos.get(reg.iso) || null;
  const res = montarResumo(reg.empresas || [], deb);
  const sinal = (v) => (v == null || v === 0 ? "" : v > 0 ? "pos" : "neg");
  const dica = (v) => (v > 0 ? "Fluxo maior que o relatório de débito" : v < 0 ? "Relatório de débito maior que o fluxo" : "");

  // 09/11/2026 (pedido do Rocha): NA TELA a linha Diferença mostra o que AINDA FALTA justificar de cada empresa
  // (diferença − lançamentos da empresa). Justificou tudo: zera ("-" verde). O Excel exportado usa res.cols (sem este desconto)
  // e continua apontando a diferença original. Sem leitura confiável dos lançamentos, a tela mostra a diferença original.
  const lancsData = lancamentosDaData(reg.iso);
  const lancPorEmpresa = porEmpresa(lancsData);
  const nLanc = (c) => (c.codigo != null ? (lancPorEmpresa.get(String(c.codigo)) || []).length : 0);
  const colsTela = res.cols.map((c) => {
    if (c.diferenca == null) return { ...c, difTela: null };
    if (estado.lancFalha || c.codigo == null || c.codigo === "") return { ...c, difTela: c.diferenca };
    return { ...c, difTela: situacaoDaEmpresa(c.diferenca, lancPorEmpresa.get(String(c.codigo)) || []).falta };
  });
  const emCentavos = (v) => Math.round(Number(v) * 100);
  const totalTela = colsTela.reduce((s, c) => s + (c.difTela == null ? 0 : emCentavos(c.difTela)), 0) / 100;
  const divergenciasTela = colsTela.filter((c) => c.difTela != null && emCentavos(c.difTela) !== 0).length;
  const dicaTela = (c) => {
    if (c.difTela != null && nLanc(c) && c.difTela !== c.diferenca) {
      return emCentavos(c.difTela) === 0
        ? `Diferença de R$ ${moeda(c.diferenca)} justificada pelos lançamentos`
        : `Diferença original R$ ${moeda(c.diferenca)}; ainda falta justificar R$ ${moeda(c.difTela)}`;
    }
    return dica(c.difTela);
  };

  $("resumo-titulo").textContent = `Fluxo em ${rotuloIso(reg.iso)}`;
  $("resumo-fluxo").textContent = `R$ ${moeda(res.total.fluxo)}`;
  $("resumo-relatorio").textContent = deb ? `R$ ${moeda(res.total.relatorio)}` : "—";
  const dif = $("resumo-diferenca");
  dif.textContent = deb ? `R$ ${moeda(totalTela)}` : "—";
  dif.className = `kpi-val ${sinal(deb ? totalTela : null)}`;
  $("resumo-situacao").textContent = !deb ? "Aguardando o relatório de débito"
    : divergenciasTela ? plural(divergenciasTela, "divergência", "divergências") : "Sem divergência";

  const avisos = [];
  if (!deb) avisos.push(alerta("", `Importe o relatório de débito em conta de ${esc(rotuloIso(reg.iso))} para preencher a linha Relatório.`));
  else if (deb.naoSalvo) avisos.push(alerta("erro", "O relatório de débito desta data ainda não foi salvo no servidor. Importe de novo quando a comunicação voltar."));
  for (const a of res.avisos) {
    if (a.tipo === "semFluxo") avisos.push(alerta("", `${esc(a.empresa)} tem débito de R$ ${esc(moeda(a.total))} no relatório, sem valor no fluxo de ${esc(rotuloIso(reg.iso))}.`));
    if (a.tipo === "semConta") avisos.push(alerta("erro", `R$ ${esc(moeda(a.total))} debitados em conta bancária não cadastrada no NOCTUS${a.contas.length ? ` (${esc(a.contas.map((c) => `${c.banco}, Ag. ${c.agencia}, C/C ${c.conta}`).join("; "))})` : ""}: não entraram em nenhuma empresa. Confira o relatório.`));
    if (a.tipo === "naoConfere") avisos.push(alerta("erro", `${esc(a.empresa)}: o total impresso no relatório (R$ ${esc(moeda(a.total))}) não bate com a soma das solicitações (R$ ${esc(moeda(a.soma))}). Confira o relatório.`));
    if (a.tipo === "semCodigo") avisos.push(alerta("", `${esc(a.empresa)} está no fluxo, mas não tem código de empresa cadastrado: não dá para comparar com o relatório.`));
  }
  $("resumo-aviso").innerHTML = avisos.join("");
  // 03/11/2026: exportar para Excel só com o relatório de débito importado (sem ele a coluna Relatório ficaria vazia)
  const btnExp = $("btn-exportar");   // defensivo: na publicação o JS pode ir ao ar antes do HTML
  if (btnExp) {
    btnExp.disabled = !deb;
    btnExp.title = deb ? "Gerar um Excel com a tabela resumo desta data" : "Importe o relatório de débito para exportar";
  }

  // Parte 3: lançamentos da data, painel e empresas disponíveis no formulário
  estado.empresasResumo = res.cols.filter((c) => c.codigo != null && c.codigo !== "").map((c) => ({ codigo: String(c.codigo), empresa: c.empresa, diferenca: c.diferenca }));
  desenharPainel(reg, res, deb, lancsData);
  desenharValidacao(reg, res);

  // 30/10: todas as empresas à vista, sem rolagem: o quadro cresce até a largura da tela e,
  // se ainda não couber, as empresas quebram em faixas (cada faixa com Fluxo/Relatório/Diferença).
  const cols = colsTela;
  const celular = ehCelular();
  // largura da coluna pelo maior conteúdo (nome ou valor), medida com a fonte da tabela: nada fica espremido nem cortado
  const medir = (() => { const cv = document.createElement("canvas").getContext("2d");
    const fonte = getComputedStyle(document.body).fontFamily;
    return (texto, peso, px) => { cv.font = `${peso} ${px}px ${fonte}`; return cv.measureText(texto).width; }; })();
  const base = parseFloat(getComputedStyle(document.documentElement).fontSize) || 16;
  const maior = cols.reduce((m, c) => Math.max(m,
    medir((String(c.empresa) + (nLanc(c) ? ` · ${nLanc(c)}` : "")).toUpperCase(), 700, base * 0.72) * 1.06,     // cabeçalho em maiúsculas com espaçamento (e " · n" dos lançamentos)
    ...[c.fluxo, c.relatorio].filter((v) => v != null).map((v) => medir(contabil(v), 700, base * (celular ? 0.86 : 0.88))),
    // a diferença vai dentro do selo colorido: soma a folga interna do selo (.45rem de cada lado)
    ...[c.difTela].filter((v) => v != null).map((v) => medir(contabil(v), 700, base * (celular ? 0.86 : 0.88)) + base * 0.9)), 0);
  // + folga da célula (.75rem de cada lado) + margem de segurança para a fonte
  const ROTULO = celular ? 96 : 120, COL = Math.max(celular ? 96 : 104, Math.ceil(maior + base * 1.5 + 12), colMinima), SOBRA = 24;
  const pai = cartao.parentElement.clientWidth - (parseFloat(getComputedStyle(cartao.parentElement).paddingLeft) || 0)
    - (parseFloat(getComputedStyle(cartao.parentElement).paddingRight) || 0);
  const tela = document.documentElement.clientWidth - 32;
  const precisa = ROTULO + cols.length * COL + SOBRA;
  const larg = Math.max(pai, Math.min(precisa, tela));
  cartao.style.width = larg > pai ? `${larg}px` : "";
  cartao.style.maxWidth = larg > pai ? "none" : "";
  cartao.style.marginLeft = larg > pai ? `${Math.round((pai - larg) / 2)}px` : "";
  cartao.style.setProperty("--resumo-rotulo", `${ROTULO}px`);
  const porLinha = Math.max(1, Math.floor((larg - ROTULO - SOBRA) / COL));
  const faixas = Math.max(1, Math.ceil(cols.length / porLinha));
  const porFaixa = Math.ceil(cols.length / faixas);   // faixas equilibradas
  const tabela = (grupo, i) => {
    const vazias = "<td></td>".repeat(porFaixa - grupo.length);
    const nome = (c) => nLanc(c)
      ? `<button type="button" class="cab-lanc" data-cod="${esc(c.codigo)}" aria-haspopup="dialog" ` +
        `aria-label="${esc(c.empresa)}: ${plural(nLanc(c), "lançamento", "lançamentos")}. Ver detalhes">${esc(c.empresa)} · ${nLanc(c)}</button>`
      : esc(c.empresa);
    // Validação (03/11/2026): data-chave + classe "validada" só mudam a COR do texto da empresa concluída; a estrutura não muda
    const atr = (c, extra = "") => ` data-chave="${esc(chaveEmpresa(c))}"` +
      ` class="${[extra, validada(reg.iso, chaveEmpresa(c)) ? "validada" : ""].filter(Boolean).join(" ")}"`;
    const cab = grupo.map((c) => `<th scope="col"${atr(c, c.semFluxo ? "sem-fluxo" : "")} title="${esc(c.empresa)}">${nome(c)}` +
      `${c.semFluxo ? '<span class="marca">sem fluxo</span>' : ""}</th>`).join("") + "<th></th>".repeat(porFaixa - grupo.length);
    const linha = (rotulo, classe, valor) =>
      `<tr class="${classe}"><th scope="row">${rotulo}</th>${grupo.map(valor).join("")}${vazias}</tr>`;
    return `<table class="tabela-resumo"${i === 0 ? ' id="resumo-tabela"' : ""} aria-label="Fluxo × Relatório de débito por empresa` +
      `${faixas > 1 ? ` (parte ${i + 1} de ${faixas})` : ""}"><colgroup><col class="rotulo"></colgroup>` +
      `<thead><tr><th scope="col">Empresa</th>${cab}</tr></thead><tbody>` +
      linha("Fluxo", "fluxo", (c) => `<td${atr(c)}>${esc(contabil(c.fluxo))}</td>`) +
      linha("Relatório", "relatorio", (c) => `<td${atr(c)}>${c.relatorio == null ? "—" : esc(contabil(c.relatorio))}</td>`) +
      linha("Diferença", "diferenca", (c) => c.difTela == null ? "<td>—</td>"
        : `<td><span class="dif ${sinal(c.difTela) || "zero"}"${dicaTela(c) ? ` title="${esc(dicaTela(c))}"` : ""}>${esc(contabil(c.difTela))}</span></td>`) +
      "</tbody></table>";
  };
  const grupos = [];
  for (let i = 0; i < cols.length; i += porFaixa) grupos.push(cols.slice(i, i + porFaixa));
  const caixa = $("resumo-caixa") || $("resumo-tabela").parentElement;
  caixa.innerHTML = grupos.map(tabela).join("");

  // conferência com a fonte real já desenhada: se alguma célula ficou apertada (fonte do computador mais larga
  // que a medida, como no Windows do Rocha em 30/10), refaz uma vez com a coluna na largura que faltou
  if (!colMinima) {
    const FOLGA = 8;
    let falta = 0;
    for (const cel of caixa.querySelectorAll("thead th[scope=col], tbody td")) {
      const cs = getComputedStyle(cel);
      const util = cel.clientWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight);
      const dif = cel.querySelector(".dif");
      const conteudo = dif ? dif.getBoundingClientRect().width + FOLGA
        : cel.scrollWidth - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight);
      if (cel.textContent && conteudo > util + 0.5) falta = Math.max(falta, conteudo - util);
    }
    if (falta > 0) { desenharResumo(reg, Math.ceil(COL + falta + 2)); return; }
  }
  desenharDetalhe();
}

/* ------------------------------------------------------------ Parte 3: lançamentos (modelo A, 03/11/2026) */
const lancamentosDaData = (iso) => estado.lancamentos.filter((l) => l.data_relatorio === iso);
/** Valor com sinal explícito: "+5.000,00" explica fluxo maior; "−100,00" explica débito maior. */
const moedaSinal = (v) => (v > 0 ? "+" : v < 0 ? "−" : "") + moeda(Math.abs(v));

/** Selo "Falta justificar": laranja = fluxo maior sem explicação; vermelho = passou/débito maior; verde = justificado. */
function seloFalta(f) {
  if (f.situacao === "semRelatorio") return { classe: "", texto: "Aguardando o relatório de débito", dica: "" };
  if (f.situacao === "justificado") return { classe: "ok", texto: "Justificado", dica: "Os lançamentos explicam toda a diferença." };
  if (f.situacao === "falta") return { classe: "pos", texto: `R$ ${moeda(f.falta)}`, dica: "Ainda falta explicar fluxo maior que o relatório de débito." };
  return { classe: "neg", texto: `R$ −${moeda(Math.abs(f.falta))}`, dica: "Os lançamentos passam da diferença (ou há débito maior ainda sem explicação)." };
}

function desenharPainel(reg, res, deb, lancsData) {
  const aside = $("painel-lanc");
  if (!aside) return;   // defensivo: na publicação o JS vai ao ar antes do HTML
  aside.classList.remove("oculto");
  const cartao = $("lanc-cartao"), btn = $("btn-lanc");
  if (estado.lancFalha) {   // sem leitura confiável não se mostra soma nem se aceita novo lançamento
    cartao.classList.add("oculto");
    btn.disabled = true;
    return;
  }
  cartao.classList.remove("oculto");
  btn.disabled = false;
  const { porCategoria, total } = somarPorCategoria(lancsData);
  $("lanc-categorias").innerHTML = CATEGORIAS.map((c) =>
    `<div class="lanc-linha"><span>${esc(c.nome)}</span><span class="lanc-val">${esc(contabil(porCategoria[c.id]))}</span></div>`).join("");
  $("lanc-total").textContent = contabil(total);
  const dif = deb ? res.total.diferenca : null;
  const celDif = $("lanc-dif");
  celDif.textContent = dif == null ? "—" : contabil(dif);
  celDif.className = `lanc-val ${dif == null || dif === 0 ? "" : dif > 0 ? "pos" : "neg"}`;
  const selo = seloFalta(faltaJustificar(dif, total));
  const pill = $("lanc-falta");
  pill.textContent = selo.texto;
  pill.className = `lanc-pill ${selo.classe}`;
  pill.title = selo.dica;
}

/** Detalhe dos lançamentos de uma empresa (aparece sob o cabeçalho "NOME · n" da tabela resumo). */
function desenharDetalhe() {
  const el = $("lanc-detalhe");
  if (!el) return;
  const reg = estado.atual && estado.datas.get(estado.atual);
  const cod = estado.detalhe;
  const lancs = reg && cod != null ? (porEmpresa(lancamentosDaData(reg.iso)).get(String(cod)) || []) : [];
  const col = reg ? estado.empresasResumo.find((c) => c.codigo === String(cod)) : null;
  const btn = el.parentElement?.querySelector(`.cab-lanc[data-cod="${CSS.escape(String(cod))}"]`);
  if (!reg || cod == null || !lancs.length || !col || !btn) {
    estado.detalhe = null; estado.confirmaExcluir = null;
    el.classList.add("oculto"); el.innerHTML = "";
    return;
  }
  const sit = situacaoDaEmpresa(col.diferenca, lancs);
  const selo = seloFalta({ situacao: sit.situacao, falta: sit.falta });
  const itens = lancs.map((l) => {
    const confirma = estado.confirmaExcluir === l.id;
    return `<li class="lanc-item" data-id="${l.id}">` +
      `<div class="lanc-item__topo"><strong>${esc(NOME_CATEGORIA[l.categoria] || l.categoria)}</strong>` +
      `<span class="lanc-val ${l.valor > 0 ? "pos" : "neg"}">${esc(moedaSinal(l.valor))}</span></div>` +
      `<div class="lanc-item__desc">${esc(l.descricao)}</div>` +
      (l.banco ? `<div class="lanc-item__banco">${esc(l.banco)}</div>` : "") +
      (confirma
        ? `<div class="lanc-item__confirma"><span>Excluir este lançamento?</span>` +
          `<button type="button" class="lanc-mini lanc-mini--perigo" data-acao="excluir-sim" data-id="${l.id}">Sim, excluir</button>` +
          `<button type="button" class="lanc-mini" data-acao="excluir-nao">Cancelar</button></div>`
        : `<div class="lanc-item__acoes">` +
          `<button type="button" class="lanc-mini lanc-mini--discreto lanc-mini--icone" data-acao="excluir" data-id="${l.id}" ` +
          `aria-label="Excluir lançamento" title="Excluir lançamento">${ICONE_LIXEIRA}</button>` +
          `<button type="button" class="lanc-mini lanc-mini--discreto lanc-mini--icone" data-acao="editar" data-id="${l.id}" ` +
          `aria-label="Editar lançamento" title="Editar lançamento">${ICONE_LAPIS}</button></div>`) +
      `</li>`;
  }).join("");
  const antes = el.querySelector(".lanc-detalhe__msg")?.innerHTML || "";
  el.innerHTML =
    `<div class="lanc-detalhe__topo"><h3 id="lanc-detalhe-titulo">${esc(col.empresa)} · ${plural(lancs.length, "lançamento", "lançamentos")}</h3>` +
    `<button type="button" class="lanc-fechar" data-acao="fechar" aria-label="Fechar" title="Fechar">${ICONE_X}</button></div>` +
    `<div class="lanc-detalhe__msg" aria-live="polite">${antes}</div>` +
    `<ul class="lanc-itens">${itens}</ul>` +
    `<div class="lanc-detalhe__rodape"><div><span>Lançado </span><strong>${esc(moeda(sit.lancado))}</strong>` +
    `<span> de </span><strong>${col.diferenca == null ? "—" : esc(moeda(col.diferenca))}</strong></div>` +
    `<div class="lanc-detalhe__falta"><span>${sit.situacao === "justificado" ? "Situação" : "Falta"}</span>` +
    `<span class="lanc-pill ${selo.classe}" title="${esc(selo.dica)}">${esc(sit.situacao === "falta" ? moeda(sit.falta) : selo.texto)}</span></div></div>`;
  el.classList.remove("oculto");
  // posição: logo abaixo do cabeçalho clicado, sem passar das bordas do cartão
  const cartao = el.parentElement;
  const cr = cartao.getBoundingClientRect(), br = btn.getBoundingClientRect();
  const larg = el.offsetWidth;
  const esquerda = Math.max(8, Math.min(br.left - cr.left, cr.width - larg - 8));
  el.style.left = `${Math.round(esquerda)}px`;
  el.style.top = `${Math.round(br.bottom - cr.top + 6)}px`;
}

function alternarDetalhe(cod) {
  const mesmo = estado.detalhe === String(cod);
  estado.detalhe = mesmo ? null : String(cod);
  estado.detalheIso = estado.atual;
  estado.confirmaExcluir = null;
  const el = $("lanc-detalhe");
  if (el) el.querySelector(".lanc-detalhe__msg")?.replaceChildren();
  desenharDetalhe();
  if (estado.detalhe) {
    const el = $("lanc-detalhe");
    try { el?.scrollIntoView({ block: "nearest" }); } catch { /* sem rolagem automática, segue */ }
    el?.querySelector("[data-acao=fechar]")?.focus({ preventScroll: true });
  }
}

function fecharDetalhe(devolverFoco = false) {
  const cod = estado.detalhe;
  estado.detalhe = null; estado.confirmaExcluir = null;
  desenharDetalhe();
  if (devolverFoco && cod != null) document.querySelector(`.cab-lanc[data-cod="${CSS.escape(String(cod))}"]`)?.focus();
}

async function aoClicarDetalhe(ev) {
  const b = ev.target.closest("[data-acao]");
  if (!b) return;
  const acao = b.dataset.acao;
  if (acao === "fechar") { fecharDetalhe(true); return; }
  if (acao === "editar") {
    const l = estado.lancamentos.find((x) => x.id === Number(b.dataset.id));
    if (l) abrirDialogo(true, l);
    return;
  }
  if (acao === "excluir") { estado.confirmaExcluir = Number(b.dataset.id); desenharDetalhe(); return; }
  if (acao === "excluir-nao") { estado.confirmaExcluir = null; desenharDetalhe(); return; }
  if (acao === "excluir-sim") {
    const id = Number(b.dataset.id);
    b.disabled = true;
    const msg = $("lanc-detalhe").querySelector(".lanc-detalhe__msg");
    try {
      await excluirLancamento(id);
    } catch (e) {
      estado.confirmaExcluir = null;
      desenharDetalhe();
      const m = $("lanc-detalhe")?.querySelector(".lanc-detalhe__msg");
      if (m) m.innerHTML = alerta("erro", esc(msgErro(e, "Não consegui excluir o lançamento")));
      return;
    }
    estado.lancamentos = estado.lancamentos.filter((l) => l.id !== id);
    estado.confirmaExcluir = null;
    const reg = estado.atual && estado.datas.get(estado.atual);
    if (reg) desenharResumo(reg);
    $("lanc-msg").innerHTML = alerta("ok", "Lançamento excluído.");
    if (msg) msg.replaceChildren();
  }
}

/* formulário "Novo lançamento" */
const CAMPOS_ERRO = ["categoria", "valor", "empresa", "banco", "descricao"];
function limparErrosLanc() {
  for (const c of CAMPOS_ERRO) { const e = $(`erro-${c}`); if (e) e.textContent = ""; }
  $("lanc-form-msg").replaceChildren();
}
function atualizarBancos() {
  const caixa = $("lanc-banco-caixa");
  const ehOutros = $("lanc-categoria").value === "outros_bancos";
  caixa.classList.toggle("oculto", !ehOutros);
  if (!ehOutros) return;
  const cod = $("lanc-empresa").value;
  const contas = cod ? contasDaEmpresa(cod) : [];
  const nome = estado.empresasResumo.find((c) => c.codigo === cod)?.empresa;
  $("lanc-banco-rotulo").textContent = nome ? `Banco (${nome})` : "Banco";
  const sel = $("lanc-banco");
  sel.innerHTML = (contas.length === 1 ? "" : `<option value="">${contas.length ? "Selecione o banco" : "Sem conta cadastrada"}</option>`) +
    contas.map((c) => `<option value="${esc(c.rotulo)}">${esc(c.rotulo)}</option>`).join("");
  sel.disabled = !contas.length;
  $("erro-banco").textContent = cod && !contas.length ? "Esta empresa não tem conta bancária cadastrada no NOCTUS." : "";
}
function abrirDialogo(abrir, editar = null) {
  const dlg = $("lanc-dialogo"), fundo = $("lanc-fundo"), btn = $("btn-lanc");
  if (!dlg) return;
  if (abrir) {
    const reg = estado.atual && estado.datas.get(estado.atual);
    if (!reg || estado.lancFalha) return;
    fecharDetalhe();
    estado.dialogoIso = editar ? editar.data_relatorio : reg.iso;
    estado.editandoId = editar ? editar.id : null;
    $("lanc-dialogo-titulo").textContent = editar ? "Editar lançamento" : "Novo lançamento";
    $("lanc-salvar").textContent = editar ? "Salvar alterações" : "Salvar lançamento";
    $("lanc-categoria").innerHTML = CATEGORIAS.map((c) => `<option value="${c.id}">${esc(c.nome)}</option>`).join("");
    $("lanc-empresa").innerHTML = estado.empresasResumo.map((c) => `<option value="${esc(c.codigo)}">${esc(c.empresa)}</option>`).join("");
    // empresa sugerida: a primeira que ainda tem diferença a justificar
    const lancPor = porEmpresa(lancamentosDaData(reg.iso));
    const pendente = estado.empresasResumo.find((c) => c.diferenca != null &&
      situacaoDaEmpresa(c.diferenca, lancPor.get(c.codigo) || []).falta !== 0);
    $("lanc-empresa").value = (pendente || estado.empresasResumo[0])?.codigo ?? "";
    $("lanc-valor").value = ""; $("lanc-descricao").value = "";
    if (editar) {   // formulário preenchido com o lançamento escolhido
      $("lanc-categoria").value = editar.categoria;
      $("lanc-empresa").value = editar.empresa_codigo;
      $("lanc-valor").value = (editar.valor < 0 ? "-" : "") + moeda(Math.abs(editar.valor));
      $("lanc-descricao").value = editar.descricao;
    }
    limparErrosLanc();
    atualizarBancos();
    if (editar && editar.banco) $("lanc-banco").value = editar.banco;
    if (!estado.empresasResumo.length) {
      $("lanc-form-msg").innerHTML = alerta("erro", "Não há empresa com código cadastrado nesta data para receber lançamento.");
    }
  }
  if (!abrir) {   // ao fechar, o formulário volta ao modo "Novo lançamento"
    estado.editandoId = null;
    $("lanc-dialogo-titulo").textContent = "Novo lançamento";
    $("lanc-salvar").textContent = "Salvar lançamento";
  }
  dlg.classList.toggle("oculto", !abrir);
  fundo.classList.toggle("oculto", !abrir);
  btn.setAttribute("aria-expanded", String(abrir));
  if (abrir) {
    try { dlg.scrollIntoView({ block: "nearest" }); } catch { /* sem rolagem automática, segue */ }
    $("lanc-valor").focus({ preventScroll: true });
  }
}

async function enviarLancamento(ev) {
  ev.preventDefault();
  if (estado.salvandoLanc) return;
  limparErrosLanc();
  const iso = estado.dialogoIso;
  const editando = estado.editandoId != null ? estado.lancamentos.find((l) => l.id === estado.editandoId) || null : null;
  const r = validarLancamento({
    categoria: $("lanc-categoria").value, valorTexto: $("lanc-valor").value, empresaCodigo: $("lanc-empresa").value,
    empresas: estado.empresasResumo, banco: $("lanc-banco").value, descricao: $("lanc-descricao").value,
  });
  if (!r.ok) {
    for (const [campo, texto] of Object.entries(r.erros)) { const e = $(`erro-${campo}`); if (e) e.textContent = texto; }
    const primeiro = CAMPOS_ERRO.find((c) => r.erros[c]);
    ({ categoria: "lanc-categoria", valor: "lanc-valor", empresa: "lanc-empresa", banco: "lanc-banco", descricao: "lanc-descricao" }[primeiro]
      && $({ categoria: "lanc-categoria", valor: "lanc-valor", empresa: "lanc-empresa", banco: "lanc-banco", descricao: "lanc-descricao" }[primeiro])?.focus());
    return;
  }
  estado.salvandoLanc = true;
  const salvar = $("lanc-salvar");
  salvar.disabled = true; salvar.textContent = "Salvando…";
  try {
    const gravado = await salvarLancamento(r.lancamento, iso);
    estado.lancamentos.push(gravado);
    // Editar = grava a versão nova e só depois exclui (logicamente) a anterior: o histórico fica no banco e nenhuma
    // regra do banco que proíbe alterar valor foi afrouxada. Se a exclusão falhar, a tela avisa (a anterior continua contando).
    let falhaExcluir = null;
    if (editando) {
      try {
        await excluirLancamento(editando.id);
        estado.lancamentos = estado.lancamentos.filter((l) => l.id !== editando.id);
      } catch (e2) { falhaExcluir = e2; }
    }
    abrirDialogo(false);
    $("btn-lanc").focus();
    const reg = estado.atual && estado.datas.get(estado.atual);
    if (reg) desenharResumo(reg);
    const resumoLanc = `${esc(NOME_CATEGORIA[gravado.categoria])}, ${esc(moedaSinal(gravado.valor))} (${esc(gravado.empresa)})`;
    $("lanc-msg").innerHTML = falhaExcluir
      ? alerta("erro", esc(msgErro(falhaExcluir, "A alteração foi salva, mas não consegui excluir a versão anterior, que continua somando. Exclua-a manualmente")))
      : alerta("ok", editando ? `Lançamento alterado: ${resumoLanc}.` : `Lançamento salvo: ${resumoLanc}.`);
  } catch (e) {
    $("lanc-form-msg").innerHTML = alerta("erro", esc(msgErro(e, "Não consegui salvar o lançamento")));
  } finally {
    estado.salvandoLanc = false;
    salvar.disabled = false; salvar.textContent = estado.editandoId != null ? "Salvar alterações" : "Salvar lançamento";
  }
}

/** Ao mudar o tamanho da janela, refaz a tabela resumo (largura do quadro e faixas). */
let refazerResumo = null;
function aoRedimensionar() {
  clearTimeout(refazerResumo);
  refazerResumo = setTimeout(() => { const reg = estado.atual && estado.datas.get(estado.atual); if (reg && estado.aba === "fluxo") desenharResumo(reg); }, 120);
}

/* ------------------------------------------------------------ calendário (modelo A, 30/10) */
const MESES = ["janeiro","fevereiro","março","abril","maio","junho","julho","agosto","setembro","outubro","novembro","dezembro"];
const isoDe = (a, m, d) => `${a}-${String(m + 1).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
function hojeIso() { const h = new Date(); return isoDe(h.getFullYear(), h.getMonth(), h.getDate()); }
function desenharCalendario() {
  const caixa = $("cal-dias");
  if (!caixa) return;
  const [a, m] = estado.calMes;
  $("cal-mes").textContent = `${MESES[m][0].toUpperCase()}${MESES[m].slice(1)} de ${a}`;
  const primeiro = new Date(a, m, 1).getDay();       // 0 = domingo
  const hoje = hojeIso();
  let html = "";
  for (let i = 0; i < 42; i++) {
    const dt = new Date(a, m, 1 - primeiro + i);
    const iso = isoDe(dt.getFullYear(), dt.getMonth(), dt.getDate());
    const doMes = dt.getMonth() === m;
    const tem = estado.datas.has(iso);
    const cls = ["cal-dia", tem ? "tem" : "", doMes ? "" : "fora", iso === hoje ? "hoje" : ""].filter(Boolean).join(" ");
    const rot = `${rotuloIso(iso)}${tem ? ", com fluxo importado" : ", sem fluxo"}`;
    html += `<button type="button" class="${cls}" data-iso="${iso}" aria-label="${rot}"` +
      `${tem ? ` aria-pressed="${iso === estado.atual}"` : " disabled"}>${dt.getDate()}</button>`;
  }
  caixa.innerHTML = html;
  desenharAnos(a);
}
/* 31/12/2026 (pedido do Rocha): troca de ano direto no calendário. Sempre 2026 e 2027, mais o ano de hoje e os anos com fluxo. */
function anosDoCalendario() {
  return [...new Set([2026, 2027, new Date().getFullYear(), ...[...estado.datas.keys()].map((iso) => Number(iso.slice(0, 4)))])].sort();
}
function desenharAnos(aberto) {
  const caixa = $("cal-anos");
  if (!caixa) return;
  caixa.innerHTML = anosDoCalendario().map((ano) =>
    `<button type="button" class="cal-ano" data-ano="${ano}" aria-pressed="${ano === aberto}">${ano}</button>`).join("");
}
/** Vai para o mês do último fluxo importado no ano; sem fluxo, janeiro (indo para a frente) ou dezembro (voltando). */
function irParaAno(ano) {
  const ultima = [...estado.datas.keys()].filter((iso) => Number(iso.slice(0, 4)) === ano).sort().at(-1);
  estado.calMes = [ano, ultima ? Number(ultima.slice(5, 7)) - 1 : ano > estado.calMes[0] ? 0 : 11];
  desenharCalendario();
  $("cal-anos")?.querySelector(`[data-ano="${ano}"]`)?.focus();
}
function abrirCalendario(abrir) {
  const pop = $("cal-pop"), btn = $("btn-cal");
  if (!pop || !btn) return;
  const ja = !pop.classList.contains("oculto");
  const vai = abrir ?? !ja;
  if (vai) {
    const base = estado.atual || hojeIso();
    estado.calMes = [Number(base.slice(0, 4)), Number(base.slice(5, 7)) - 1];
    desenharCalendario();
  }
  pop.classList.toggle("oculto", !vai);
  btn.setAttribute("aria-expanded", String(vai));
  if (vai) (pop.querySelector('.cal-dia[aria-pressed="true"]') || pop.querySelector(".cal-dia.tem") || $("cal-prox"))?.focus();
}
function andarMes(sentido) {
  let [a, m] = estado.calMes; m += sentido;
  if (m < 0) { m = 11; a--; } if (m > 11) { m = 0; a++; }
  estado.calMes = [a, m]; desenharCalendario();
}

function ligarTela() {
  const solta = $("solta");
  const input = $("arquivo");
  solta.addEventListener("click", () => input.click());
  solta.addEventListener("keydown", (ev) => {
    if (ev.key === "Enter" || ev.key === " ") { ev.preventDefault(); input.click(); }
  });
  input.addEventListener("change", () => {
    const f = input.files?.[0];
    input.value = "";
    if (f) importar(f);
  });
  ["dragenter", "dragover"].forEach((t) => solta.addEventListener(t, (ev) => { ev.preventDefault(); solta.classList.add("ativa"); }));
  ["dragleave", "drop"].forEach((t) => solta.addEventListener(t, (ev) => { ev.preventDefault(); solta.classList.remove("ativa"); }));
  solta.addEventListener("drop", (ev) => {
    const f = ev.dataTransfer?.files?.[0];
    if (f) importar(f);
  });
  // × de qualquer mensagem do módulo: remove só aquela mensagem
  $("modulo").addEventListener("click", (ev) => {
    const x = ev.target.closest(".alerta__x");
    if (x) x.closest(".alerta")?.remove();
  });
  const ligar = (id, fn) => { const el = $(id); if (el) el.addEventListener("click", fn); };
  ligar("datas-ant", () => { estado.inicioDatas = Math.max(0, estado.inicioDatas - visiveis()); desenharDatasSemMudar(); });
  ligar("datas-prox", () => { estado.inicioDatas += visiveis(); desenharDatasSemMudar(); });
  ligar("btn-exportar", exportarResumo);
  if ($("comp-dialogo")) {   // composição por conta: o <dialog> já devolve o foco e fecha com Esc
    $("cartao-tabela").addEventListener("click", (ev) => {
      const b = ev.target.closest(".ver-contas");
      if (b) abrirComposicao(b.dataset.empresa);
    });
    ligar("comp-fechar", () => $("comp-dialogo").close());
    $("comp-dialogo").addEventListener("click", (ev) => { if (ev.target === ev.currentTarget) ev.currentTarget.close(); });
  }
  // Validação (opcional): o botão mostra/oculta a tabela; as caixas gravam no servidor (defensivo: HTML antigo não tem o bloco)
  if ($("btn-validacao")) {
    ligar("btn-validacao", () => {
      estado.validAberta = !estado.validAberta;
      const reg = estado.atual && estado.datas.get(estado.atual);
      if (reg) atualizarValidacao(reg.iso);
    });
    $("validacao-corpo").addEventListener("change", (ev) => {
      const cb = ev.target.closest(".valid-cb");
      const reg = estado.atual && estado.datas.get(estado.atual);
      if (!cb || !reg || estado.validFalha) return;
      marcarValidacao(reg.iso, cb.dataset.chave, cb.dataset.empresa, cb.dataset.item, cb.checked);
    });
  }
  // Parte 3: lançamentos (defensivo: HTML antigo não tem o painel)
  if ($("btn-lanc")) {
    ligar("btn-lanc", () => abrirDialogo($("lanc-dialogo").classList.contains("oculto")));
    ligar("lanc-fechar", () => { abrirDialogo(false); $("btn-lanc").focus(); });
    ligar("lanc-cancelar", () => { abrirDialogo(false); $("btn-lanc").focus(); });
    ligar("lanc-fundo", () => abrirDialogo(false));
    $("lanc-form").addEventListener("submit", enviarLancamento);
    $("lanc-categoria").addEventListener("change", atualizarBancos);
    $("lanc-empresa").addEventListener("change", atualizarBancos);
    $("lanc-detalhe").addEventListener("click", aoClicarDetalhe);
    document.addEventListener("click", (ev) => {
      const b = ev.target.closest(".cab-lanc");
      if (b) { alternarDetalhe(b.dataset.cod); return; }
      if (estado.detalhe == null) return;
      // composedPath: o clique pode ter redesenhado (e soltado) o elemento clicado dentro do detalhe
      if (ev.composedPath().some((n) => n.id === "lanc-detalhe")) return;
      fecharDetalhe();
    });
    document.addEventListener("keydown", (ev) => {
      if (ev.key !== "Escape") return;
      if (!$("lanc-dialogo").classList.contains("oculto")) { abrirDialogo(false); $("btn-lanc").focus(); }
      else if (estado.detalhe != null) fecharDetalhe(true);
    });
  }
  // Abas e Saldo do Dia (defensivo: HTML antigo não tem as abas)
  if ($("aba-saldo")) {
    ligar("aba-btn-fluxo", () => trocarAba("fluxo"));
    ligar("aba-btn-saldo", () => trocarAba("saldo"));
    $("aba-btn-fluxo").parentElement.addEventListener("keydown", (ev) => {
      if (ev.key !== "ArrowLeft" && ev.key !== "ArrowRight") return;
      const nomes = ABAS.filter((n) => $(`aba-${n}`));
      const vai = nomes[(nomes.indexOf(estado.aba) + (ev.key === "ArrowRight" ? 1 : nomes.length - 1)) % nomes.length];
      trocarAba(vai); $(`aba-btn-${vai}`).focus();
    });
    if ($("aba-transf")) {
      ligar("aba-btn-transf", () => trocarAba("transf"));
      ligarQuadro();
      ligar("transf-ant", () => { estado.inicioDatas = Math.max(0, estado.inicioDatas - visiveis()); desenharFaixaDatas("transf"); });
      ligar("transf-prox", () => { estado.inicioDatas += visiveis(); desenharFaixaDatas("transf"); });
      $("transf-datas").addEventListener("click", (ev) => {
        const b = ev.target.closest(".data-btn");
        if (b) { estado.atual = b.dataset.iso; desenhar(); }
      });
      $("aba-transf").addEventListener("click", (ev) => {
        if (!ev.target.closest(".transf-ir-saldo")) return;
        trocarAba("saldo"); $("aba-btn-saldo").focus();
      });
    }
    ligar("saldo-ant", () => { estado.inicioDatas = Math.max(0, estado.inicioDatas - visiveis()); desenharSaldo(); });
    ligar("saldo-prox", () => { estado.inicioDatas += visiveis(); desenharSaldo(); });
    $("saldo-datas").addEventListener("click", (ev) => {
      const b = ev.target.closest(".data-btn");
      if (!b) return;
      estado.atual = b.dataset.iso;
      desenhar();
    });
    $("saldo-busca").addEventListener("input", (ev) => {
      estado.saldoBusca = ev.target.value;
      if (estado.atual) desenharListaSaldo(estado.atual);
    });
    $("saldo-so-vazios").addEventListener("change", (ev) => {
      estado.saldoSoVazios = ev.target.checked;
      if (estado.atual) desenharListaSaldo(estado.atual);
    });
    const lista = $("saldo-lista");
    lista.addEventListener("focusin", (ev) => { if (ev.target.classList?.contains("saldo-input")) ev.target.select(); });
    lista.addEventListener("keydown", (ev) => {   // Enter vai ao próximo campo (o valor é gravado ao sair do campo)
      const el = ev.target;
      if (ev.key !== "Enter" || !el.classList?.contains("saldo-input")) return;
      ev.preventDefault();
      const campos = [...lista.querySelectorAll(".saldo-input")];
      const prox = campos[campos.indexOf(el) + 1];
      if (prox) prox.focus(); else el.blur();
    });
    lista.addEventListener("change", (ev) => {
      const el = ev.target;
      if (!el.classList?.contains("saldo-input") || estado.saldoFalha) return;
      const iso = el.dataset.iso, id = el.dataset.linha, l = linhaSaldo(id);
      if (!l || iso !== estado.atual) return;
      const anterior = saldoDe(iso, id);
      const r = lerSaldo(el.value);
      if (!r.ok) {
        $("saldo-msg").insertAdjacentHTML("afterbegin", alerta("erro", esc(`${l.empresa} (${l.banco}${l.conta ? ` ${l.conta}` : ""}): ${r.motivo}`)));
        el.value = formatarSaldo(anterior);
        return;
      }
      el.value = formatarSaldo(r.valor);
      if (r.valor === anterior) return;   // nada mudou: não grava
      definirSaldo(iso, id, r.valor);
    });
  }
  window.addEventListener("resize", aoRedimensionar);
  // a largura das colunas é medida com a fonte Inter: quando ela termina de carregar, mede de novo
  try {
    document.fonts?.ready?.then(aoRedimensionar);
    document.fonts?.addEventListener?.("loadingdone", aoRedimensionar);   // fonte que chega depois da primeira medida
  } catch { /* sem a API de fontes, segue com a medida atual */ }
  ligar("btn-cal", () => abrirCalendario());
  ligar("cal-ant", () => andarMes(-1));
  ligar("cal-prox", () => andarMes(1));
  $("cal-anos")?.addEventListener("click", (ev) => {
    ev.stopPropagation();   // os botões são redesenhados no clique: sem isto o "clique fora" fecharia o calendário
    const b = ev.target.closest("[data-ano]");
    if (b) irParaAno(Number(b.dataset.ano));
  });
  ligar("cal-hoje", () => { const h = hojeIso(); estado.calMes = [Number(h.slice(0, 4)), Number(h.slice(5, 7)) - 1]; desenharCalendario(); });
  ligar("cal-dias", (ev) => {
    const d = ev.target.closest(".cal-dia.tem");
    if (!d) return;
    estado.atual = d.dataset.iso; abrirCalendario(false); desenhar();
  });
  document.addEventListener("keydown", (ev) => {
    const pop = $("cal-pop");
    if (ev.key === "Escape" && pop && !pop.classList.contains("oculto")) { abrirCalendario(false); $("btn-cal")?.focus(); }
  });
  document.addEventListener("click", (ev) => {
    const pop = $("cal-pop");
    if (pop && !pop.classList.contains("oculto") && !ev.target.closest("#cal-pop, #btn-cal")) abrirCalendario(false);
  });
  $("datas").addEventListener("click", (ev) => {
    const b = ev.target.closest(".data-btn");
    if (!b) return;
    estado.atual = b.dataset.iso;
    desenhar();
  });
}

/* ------------------------------------------------------------ início */
async function iniciar() {
  // mesmo comportamento da Conferência: quem ainda não cadastrou o e-mail de recuperação vai cadastrar
  if (sessaoGravada()?.precisaEmail) { location.replace("../conta/#email"); return; }
  // 29/12/2026: abre para quem tem o módulo liberado em Configurações > Usuários (antes, só administradores)
  const situacao = await situacaoModulo("controle-bancario", tokenServidor);
  if (situacao !== "sim") { telaSemModulo(situacao); return; }
  $("modulo").classList.remove("oculto");
  // 01/12/2026: o guia do Controlador Bancário continua só para administrador confirmado no servidor
  if (ehAdminNoNavegador()) adminConfirmado().then((r) => { if (r === "sim") $("btn-guia")?.classList.remove("oculto"); });
  ligarTela();
  // 28/12/2026: contas da empresa vêm do banco; sem elas não dá para saber de quem é cada débito, então nada abre
  try {
    await carregarCadastros(servidor);
    preencherContasSaldo(contasDoSaldo());
    iniciarQuadro();   // não segura a tela: se falhar, só o quadro de lançamento avisa
  } catch (e) {
    $("upload-msg").innerHTML = alerta("erro", esc(msgErro(e, "Não consegui carregar os cadastros da empresa. Recarregue a página")));
    return;
  }
  try {
    await carregarSalvos();
  } catch (e) {
    $("upload-msg").innerHTML = alerta("erro", esc(msgErro(e, "Não consegui carregar os relatórios já importados")));
    return;
  }
  try {
    await carregarDebitos();
  } catch (e) {
    $("upload-msg").innerHTML = alerta("erro", esc(msgErro(e, "Não consegui carregar os relatórios de débito já importados")));
  }
  // Parte 3: se os lançamentos não carregarem, o painel não mostra soma (poderia enganar) e o aviso explica
  try {
    await carregarLancamentos();
  } catch (e) {
    estado.lancFalha = true;
    const m = $("lanc-msg");
    if (m) m.innerHTML = alerta("erro", esc(msgErro(e, "Não consegui carregar os lançamentos")));
  }
  // Validação (opcional): se não carregar, nada fica verde, as caixas ficam travadas e o aviso explica (sem texto técnico)
  try {
    await carregarValidacoes();
  } catch (e) {
    estado.validFalha = true;
    const m = $("validacao-msg");
    if (m) m.innerHTML = alerta("erro", esc(msgErro(e, "Não consegui carregar as validações já feitas")));
  }
  // Saldo do Dia: se não carregar, os campos ficam travados e nada é mostrado como salvo (sem texto técnico)
  try {
    await carregarSaldos();
  } catch (e) {
    estado.saldoFalha = true;
    const m = $("saldo-msg");
    if (m) m.innerHTML = alerta("erro", esc(msgErro(e, "Não consegui carregar os saldos já informados")));
  }
  desenhar();
}

iniciar().catch((e) => { registrarErro(e, "abertura do Controle Bancário"); });
