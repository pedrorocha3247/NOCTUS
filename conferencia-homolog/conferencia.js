/**
 * Módulo de Conferência de Pagamentos — NOCTUS
 *
 * O relatório é lido e a planilha é gerada no próprio navegador. O progresso
 * (pareceres) fica no navegador E no servidor (Supabase), para aparecer em
 * qualquer computador em que o usuário entrar — ver a seção "servidor".
 */
// "../conferencia/vendor": a homologação (conferencia-homolog/) não tem a pasta
// vendor própria; assim as duas pastas usam as mesmas bibliotecas.
import * as pdfjsLib from "../conferencia/vendor/pdf.min.mjs";
import { parseRelatorio, parseRelatorioExcel } from "./parser.js";
import { verificarPoder } from "./poderes.js";
import { rotuloEmpresa } from "./contas.js";
import { carregarCadastros, cadastrosProntos } from "./cadastros.js";
import { aplicarDuplicidades } from "./duplicidade.js";

pdfjsLib.GlobalWorkerOptions.workerSrc =
  new URL("../conferencia/vendor/pdf.worker.min.mjs", import.meta.url).href;

const ORDEM = ["TRANSFERÊNCIA", "TED", "DÉBITO EM CONTA", "PIX", "BOLETO"];
const STATUS = [
  { valor: "Aprovado",                   id: "aprovado"   },
  { valor: "Aguardando esclarecimentos", id: "aguardando" },
  { valor: "Recusado",                   id: "recusado"   },
  // 22/10/2026, pedido do Rocha: quarto status, em amarelo (atalho 4)
  { valor: "Complementar",               id: "complementar" },
];
/**
 * Nomes usados em versões anteriores, para não perder os pareceres já dados.
 * "Aprovado com ressalva" virou "Aprovado" — a ressalva em si segue escrita
 * no texto do parecer, que é onde ela sempre esteve.
 */
const STATUS_ANTIGOS = {
  Conforme: "Aprovado",
  Ressalva: "Aprovado",
  "Aprovado com ressalva": "Aprovado",
  Retido: "Aguardando esclarecimentos",
  "Em dúvida": "Aguardando esclarecimentos",
  Devolvido: "Recusado",
};
/**
 * Quantas solicitações do lote estão em "Aguardando esclarecimentos" (24/12/2026,
 * pedido do Rocha): com alguma assim, a empresa toda conferida fica azul, não verde.
 * Só conta quem ainda está na lista. noctus_conf_resumo (banco) usa a mesma regra.
 */
const ESCLARECER = "Aguardando esclarecimentos";
const contarAguardando = (v) => (v.solicitacoes || []).filter((s) => {
  const st = v.pareceres?.[s.sn]?.status;
  return (STATUS_ANTIGOS[st] || st) === ESCLARECER;
}).length;
const textoAguardando = (n) => `${n} aguardando esclarecimentos`;
const idDoStatus = (v) => (STATUS.find((s) => s.valor === v) || {}).id || "";
const CHAVE = "noctus.conferencia";
const CHAVE_ANTIGA = "sipep.conferencia";
const CHAVE_OTN = "noctus.otn";
const OTN_PADRAO = 130.30;

/** Backend dos anexos (Supabase) — mesma sessão de login do NOCTUS (localStorage). */
const SB_URL = "https://wyyqjlwzphlhnplmirlg.supabase.co";
const SB_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Ind5eXFqbHd6cGhsaG5wbG1pcmxnIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODQyMTU0MDcsImV4cCI6MjA5OTc5MTQwN30.8TEY_BZAm7P9vwuU0Eh5jzw6rgzcPOpTXk_gBU5FQJc";
const CHAVE_SESSAO = "sipep.session";

// Login novo (16/10/2026): quem ainda não cadastrou o e-mail de recuperação
// vai para a página que pede o e-mail uma única vez, mesmo entrando direto
// por este endereço. Só sessões do login novo têm "precisaEmail".
try {
  if (JSON.parse(localStorage.getItem(CHAVE_SESSAO) || "null")?.precisaEmail) location.replace("../conta/#email");
} catch {}

const $ = (id) => document.getElementById(id);
const moeda = (v) =>
  (v ?? 0).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

/**
 * Histórico mensal do OTN (pedido do Rocha em 05/10/2026): o valor muda todo
 * mês, e quem confere precisa enxergar — e consultar — o que valeu em cada um
 * (ex.: 09/2026 = 130,30; 10/2026 = 132,34), em vez de só o último digitado.
 *
 * Guardado como JSON { "AAAA-MM": valor } em CHAVE_OTN_HIST. Ficar por mês (e
 * não uma lista de "alterações com data") garante UM valor por mês: salvar de
 * novo no mesmo mês corrige o anterior em vez de empilhar duplicata.
 *
 * Valor VIGENTE = o do mês mais recente cadastrado que não seja posterior ao
 * mês corrente. Assim, se o mês virou e ninguém atualizou, continua valendo o
 * último conhecido (e o aviso de "atualize o OTN" cobra a atualização), em vez
 * de cair no padrão e mudar os apontamentos de poder sem ninguém perceber.
 */
const CHAVE_OTN_HIST = "noctus.otn.historico";
const OTN_HISTORICO_INICIAL = { "2026-09": OTN_PADRAO };
// Nomes com inicial maiúscula (pedido do Rocha em 05/10/2026), usados em toda a
// interface do OTN: "Outubro/2026".
const MESES_PT = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
  "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
const MESES_ABR = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun",
  "Jul", "Ago", "Set", "Out", "Nov", "Dez"];
const ehMesRef = (s) => /^\d{4}-(0[1-9]|1[0-2])$/.test(String(s || ""));
const rotuloMes = (ym) => `${MESES_PT[Number(ym.slice(5, 7)) - 1]}/${ym.slice(0, 4)}`;
/** Mês corrente no formato AAAA-MM (fuso do navegador). */
const mesAtual = (d = new Date()) =>
  `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;

/** Lê o histórico (só entradas válidas: mês AAAA-MM e valor > 0). Nunca lança. */
function lerHistoricoOtn() {
  let bruto = {};
  try { bruto = JSON.parse(localStorage.getItem(CHAVE_OTN_HIST)) || {}; } catch { bruto = {}; }
  const hist = {};
  for (const [ym, v] of Object.entries(bruto)) {
    const n = Number(v);
    if (ehMesRef(ym) && isFinite(n) && n > 0) hist[ym] = n;
  }
  return hist;
}
const gravarHistoricoOtn = (hist) =>
  localStorage.setItem(CHAVE_OTN_HIST, JSON.stringify(hist));

/** Pura: valor vigente em `ym` dado um histórico (mês mais recente ≤ ym; senão o padrão). */
function otnVigenteEm(hist, ym) {
  const meses = Object.keys(hist).filter((m) => m <= ym).sort();
  return meses.length ? hist[meses[meses.length - 1]] : OTN_PADRAO;
}

/**
 * Primeira execução com histórico: parte do que o Rocha informou (09/2026 =
 * 130,30) e, se já havia um OTN salvo na versão sem histórico (CHAVE_OTN) que
 * difere disso, registra esse valor no MÊS CORRENTE — foi digitado agora, é o
 * valor que vale hoje. Roda uma vez (some depois que o histórico existe).
 */
function migrarOtn() {
  if (localStorage.getItem(CHAVE_OTN_HIST) !== null) return;
  const hist = { ...OTN_HISTORICO_INICIAL };
  const antigo = parseFloat(localStorage.getItem(CHAVE_OTN));
  if (isFinite(antigo) && antigo > 0 && antigo !== OTN_PADRAO) hist[mesAtual()] = antigo;
  gravarHistoricoOtn(hist);
}

/** Valor do OTN usado pra converter o limite de poder (em OTN) para reais. */
const otnAtual = () => otnVigenteEm(lerHistoricoOtn(), mesAtual());

let estado = { dados: null, itens: [], pareceres: {}, removidas: [], i: 0, mesclagem: null };

/* ---------------------------------------------------------------- persistência */
/**
 * A chave é a data do relatório mais a empresa. O SCK vai acrescentando
 * solicitações ao longo do dia, então o relatório da tarde é o MESMO lote da
 * manhã, com mais linhas — e não uma conferência nova. Mas cada empresa tem o
 * seu relatório, então o mesmo dia pode ter vários lotes, um por empresa.
 *
 * O relatório em EXCEL foge dessa regra na origem: sai com todas as empresas
 * juntas num arquivo só (ver parseRelatorioExcel, em parser.js). Até
 * 22/09/2026 isso virava UMA conferência mista, com uma chave fixa "todas" —
 * ruim pra emitir parecer por empresa. Desde 23/09/2026 (dividirPorEmpresa/
 * processarMultiEmpresa, em conferencia.js) cada empresa do Excel vira a sua
 * PRÓPRIA conferência, com a MESMA chave por código que o PDF sempre usou —
 * por isso este `if` abaixo não deveria mais disparar em uso normal; fica só
 * como salvaguarda (por exemplo se algum dia alguém chamar chaveLote/
 * codEmpresa direto com o `dados` cru do parser, sem passar por
 * dividirPorEmpresa primeiro). Lotes ".etodas" salvos ANTES dessa mudança são
 * migrados automaticamente (ver o fim de migrarChaves).
 */
const codEmpresa = (meta) => {
  if (meta?.multiEmpresa) return "todas";
  const m = String(meta?.empresaCodigo || meta?.empresa || "").match(/^\s*(\d{1,4})/);
  if (m) return m[1];
  const nome = String(meta?.empresaNome || meta?.empresa || "").trim();
  return nome ? nome.replace(/[^A-Za-z0-9]+/g, "-").slice(0, 24) : "sem-empresa";
};
const nomeEmpresa = (meta) =>
  meta?.empresa || meta?.empresaNome || "Empresa não identificada";

/**
 * Texto do período do relatório: "01/09/2026" para um relatório de um dia só,
 * "01/09/2026 a 18/09/2026" quando o relatório cobre vários dias (dataFim
 * diferente de dataInicio). Antes disso só dataInicio era mostrado em toda
 * parte — para um relatório de um dia só isso já era o período inteiro, mas
 * num relatório de várias semanas escondia os outros dias do usuário.
 */
const textoPeriodo = (meta) =>
  meta?.dataFim && meta.dataFim !== meta.dataInicio
    ? `${meta.dataInicio || ""} a ${meta.dataFim}`
    : (meta?.dataInicio || "");

/**
 * Chave "base" da conferência (sem usuário): identifica a conferência pelo
 * documento em si (data + empresa). Usada pelos anexos, que pertencem à
 * solicitação, não a quem está conferindo — não pode depender de login.
 */
const chaveLoteBase = (d) =>
  `${CHAVE}.${(d.meta.dataInicio || "sem-data").replace(/\//g, "-")}.e${codEmpresa(d.meta)}`;

/** Chave da conferência COM escopo de usuário — usada só para o progresso
 *  (pareceres) salvo neste navegador, que é isolado por pessoa. */
const chaveLote = (d) =>
  `${CHAVE}.${escopoUsuario()}.${(d.meta.dataInicio || "sem-data").replace(/\//g, "-")}.e${codEmpresa(d.meta)}`;

/** Campos cuja alteração invalida um parecer já dado. */
const assinatura = (s) => [s.tipo, s.valor, s.favorecido, s.cpfCnpj, s.destinacao,
                           s.poder, s.solicitante, s.competente].join("|");

/**
 * Junta o relatório recém-aberto com a conferência já gravada para aquela data.
 * O relatório novo é a verdade PARA A LISTA ATIVA: ele manda em estado.itens e
 * na validação de totais, que só pode bater com o que está impresso hoje. Os
 * pareceres já dados são preservados, menos os de solicitações que mudaram —
 * esses voltam a pendente, porque conferir R$ 10.000 não vale como parecer
 * para R$ 15.000.
 *
 * Pedido do Rocha em 25/09/2026: uma solicitação que JÁ tinha parecer (ex.:
 * Recusado, com o motivo escrito) e que some de um relatório mais novo não
 * pode perder essa informação — ele precisa continuar sabendo o motivo mesmo
 * depois que ela sumiu do SCK (retirada, cancelada etc.). Até aqui ela
 * simplesmente saía de solicitacoes/pareceres e o motivo ficava só na memória
 * de quem conferiu. Agora, junto com `sumiram` (a lista de S.N., que já
 * existia só pra aviso/contagem), esta função também devolve `removidas`:
 * uma cópia de cada solicitação sumida — todos os campos originais (S.N.,
 * valor, favorecido, tipo etc.) MAIS o status e o texto do parecer que ela
 * tinha — guardada À PARTE de estado.itens/pareceres (fora da validação de
 * totais do relatório atual) e acumulada a cada novo relatório, até que a
 * solicitação volte a aparecer (ver `reapareceram`, que restaura o parecer
 * salvo). NÃO existe hoje uma ação na tela para excluir manualmente um item
 * de "removidas" — fica lá indefinidamente até reaparecer; se algum dia
 * acumular demais, isso pode virar um pedido de melhoria separado.
 *
 * Uma solicitação que NUNCA teve parecer e simplesmente some não vira
 * "removida" — não há motivo nenhum a preservar ali, e listá-la seria ruído
 * (ela nem é uma decisão do conferente, só uma linha que nunca chegou a ser
 * olhada).
 */
function mesclar(anterior, novo) {
  const antes = new Map((anterior.solicitacoes || []).map((s) => [s.sn, s]));
  const pareceresAntigos = anterior.pareceres || {};
  // solicitações que já tinham sumido numa mesclagem anterior deste mesmo
  // lote (dia+empresa) e ficaram guardadas em "removidas" — indexadas por
  // S.N. pra checar se alguma delas voltou a constar no relatório de agora.
  const removidasAntigas = new Map((anterior.removidas || []).map((r) => [r.sn, r]));
  const pareceres = {};
  const novas = [], alteradas = [], reapareceram = [];

  for (const s of novo.solicitacoes) {
    const removidaAntes = removidasAntigas.get(s.sn);
    if (removidaAntes) {
      // reapareceu: estava sumida (já com parecer dado) e voltou a constar
      // no relatório — restaura o parecer que tinha, com a mesma regra de
      // "alterada" se os dados-chave mudaram desde que ela sumiu.
      removidasAntigas.delete(s.sn);
      reapareceram.push(s.sn);
      pareceres[s.sn] = (removidaAntes.status && assinatura(removidaAntes) !== assinatura(s))
        ? { status: "", parecer: removidaAntes.parecer }
        : { status: removidaAntes.status, parecer: removidaAntes.parecer };
      if (!pareceres[s.sn].status) alteradas.push(s.sn);
      continue;
    }
    const anteriorS = antes.get(s.sn);
    if (!anteriorS) { novas.push(s.sn); continue; }
    const p = pareceresAntigos[s.sn];
    if (!p) continue;
    if (p.status && assinatura(anteriorS) !== assinatura(s)) {
      // guarda o texto para ele reaproveitar, mas o status volta a pendente
      pareceres[s.sn] = { status: "", parecer: p.parecer };
      alteradas.push(s.sn);
    } else {
      pareceres[s.sn] = p;
    }
  }

  const agora = new Set(novo.solicitacoes.map((s) => s.sn));
  const sumidasAgora = (anterior.solicitacoes || [])
    .filter((s) => !agora.has(s.sn) && pareceresAntigos[s.sn]?.status);
  const removidasNovas = sumidasAgora.map((s) => ({
    ...s,
    status: pareceresAntigos[s.sn].status,
    parecer: pareceresAntigos[s.sn].parecer,
    removidoEm: novo.meta?.dataInicio || anterior.meta?.dataInicio || "",
  }));
  const removidas = [...removidasAntigas.values(), ...removidasNovas];
  const sumiram = sumidasAgora.map((s) => s.sn);

  return { pareceres, novas, alteradas, sumiram, removidas, reapareceram };
}

/** Pareceres do lote aberto como estavam na última leitura/gravação: base
 *  para saber o que o conferente mudou (e carimbar só isso). */
let pareceresBase = {};
const lembrarBase = () => { pareceresBase = JSON.parse(JSON.stringify(estado.pareceres || {})); };

function salvar() {
  try {
    const final = gravarLote(chaveLote(estado.dados), {
      meta: estado.dados.meta, validacao: estado.dados.validacao,
      solicitacoes: estado.dados.solicitacoes, pareceres: estado.pareceres,
      removidas: estado.removidas || [], i: estado.i,
    }, pareceresBase);
    // a junção pode ter trazido pareceres mais novos de outro computador
    estado.pareceres = final.pareceres;
    estado.removidas = final.removidas || [];
    lembrarBase();
  } catch (e) { /* modo privado, cota cheia: a conferência continua, só não persiste */ }
}

/**
 * As conferências guardadas antes de o sistema virar NOCTUS continuam valendo:
 * migra as chaves antigas na primeira abertura, sem perder nenhum parecer.
 */
function migrarChaves() {
  try {
    for (const antiga of Object.keys(localStorage)) {
      if (!antiga.startsWith(CHAVE_ANTIGA + ".")) continue;
      const nova = CHAVE + antiga.slice(CHAVE_ANTIGA.length);
      if (!localStorage.getItem(nova)) localStorage.setItem(nova, localStorage.getItem(antiga));
      localStorage.removeItem(antiga);
    }
    // chaves antigas traziam a quantidade no fim (…02-09-2026.94): agora a data basta
    for (const chave of Object.keys(localStorage)) {
      const m = chave.match(new RegExp(`^${CHAVE}\\.(\\d{2}-\\d{2}-\\d{4})\\.\\d+$`));
      if (!m) continue;
      const destino = `${CHAVE}.${m[1]}`;
      const atual = localStorage.getItem(destino);
      if (!atual) {
        localStorage.setItem(destino, localStorage.getItem(chave));
      } else {
        // duas gravações do mesmo dia: fica a de lista maior, com os pareceres somados
        const a = JSON.parse(atual), b = JSON.parse(localStorage.getItem(chave));
        const base = (b.solicitacoes || []).length > (a.solicitacoes || []).length ? b : a;
        base.pareceres = { ...(b.pareceres || {}), ...(a.pareceres || {}) };
        localStorage.setItem(destino, JSON.stringify(base));
      }
      localStorage.removeItem(chave);
    }
    // chaves só-data (…09-09-2026): agora cada empresa tem o seu lote
    for (const chave of Object.keys(localStorage)) {
      const m = chave.match(new RegExp(`^${CHAVE}\\.(\\d{2}-\\d{2}-\\d{4})$`));
      if (!m) continue;
      const v = JSON.parse(localStorage.getItem(chave));
      const destino = `${chave}.e${codEmpresa(v.meta)}`;
      if (!localStorage.getItem(destino)) localStorage.setItem(destino, localStorage.getItem(chave));
      localStorage.removeItem(chave);
    }
    for (const chave of Object.keys(localStorage)) {
      if (!chave.startsWith(CHAVE + ".")) continue;
      const v = JSON.parse(localStorage.getItem(chave));
      let mudou = false;
      for (const p of Object.values(v.pareceres || {})) {
        if (STATUS_ANTIGOS[p.status]) { p.status = STATUS_ANTIGOS[p.status]; mudou = true; }
      }
      if (mudou) localStorage.setItem(chave, JSON.stringify(v));
    }
    // conferências salvas antes do cadastro por usuário: passam a pertencer ao admin
    // (único usuário que existia antes) na primeira vez que ele abrir o módulo depois
    // desta atualização. Um usuário novo cadastrado nunca herda essas conferências.
    if (ehAdminPrincipal()) {
      for (const chave of Object.keys(localStorage)) {
        const m = chave.match(new RegExp(`^${CHAVE}\\.(\\d{2}-\\d{2}-\\d{4})\\.e(.+)$`));
        if (!m) continue;
        const destino = `${CHAVE}.${escopoUsuario()}.${m[1]}.e${m[2]}`;
        if (!localStorage.getItem(destino)) localStorage.setItem(destino, localStorage.getItem(chave));
        localStorage.removeItem(chave);
      }
    }
    // devolver órfãs: pareceres que caíram em "sem-login" porque a sessão
    // venceu no meio da conferência (ver escopoUsuario). Volta tudo para o
    // usuário atual: se ele não tem esse lote, o lote inteiro passa a ser
    // dele; se tem, entram só os pareceres que faltam no lote dele (o que ele
    // já tem não é sobrescrito). A chave órfã só é apagada depois de gravar.
    const meu = escopoUsuario();
    if (meu !== "sem-login") {
      for (const chave of Object.keys(localStorage)) {
        const m = chave.match(new RegExp(`^${CHAVE}\\.sem-login\\.(\\d{2}-\\d{2}-\\d{4})\\.e(.+)$`));
        if (!m) continue;
        const destino = `${CHAVE}.${meu}.${m[1]}.e${m[2]}`;
        const orfa = JSON.parse(localStorage.getItem(chave));
        const atual = localStorage.getItem(destino);
        if (!atual) {
          localStorage.setItem(destino, localStorage.getItem(chave));
        } else {
          const v = JSON.parse(atual);
          v.pareceres = v.pareceres || {};
          const tem = (p) => p && (p.status || p.parecer);
          for (const [sn, p] of Object.entries(orfa.pareceres || {}))
            if (tem(p) && !tem(v.pareceres[sn])) v.pareceres[sn] = p;
          localStorage.setItem(destino, JSON.stringify(v));
        }
        localStorage.removeItem(chave);
      }
    }
    // lotes ".etodas": Excel com várias empresas juntas numa ÚNICA
    // conferência, do jeito que o sistema salvava antes de 23/09/2026 —
    // separa em uma conferência por empresa (mesma regra de
    // dividirPorEmpresa/processarMultiEmpresa que passou a valer pra
    // upload novo dali pra frente), preservando o escopo do usuário dono do
    // lote (não necessariamente o usuário atual, se o navegador for
    // compartilhado) e os pareceres já dados, reagrupados por empresa.
    for (const chave of Object.keys(localStorage)) {
      const m = chave.match(new RegExp(`^${CHAVE}\\.(.+)\\.(\\d{2}-\\d{2}-\\d{4})\\.etodas$`));
      if (!m) continue;
      const [, escopo, data] = m;
      const v = JSON.parse(localStorage.getItem(chave));
      if (!v?.meta?.multiEmpresa || !Array.isArray(v.solicitacoes)) continue;
      const partes = dividirPorEmpresa({ meta: v.meta, solicitacoes: v.solicitacoes, validacao: v.validacao });
      for (const parte of partes) {
        calcularPoderes(parte.meta, parte.solicitacoes); // OTN pode ter mudado desde o save original
        const snsDaParte = new Set(parte.solicitacoes.map((s) => s.sn));
        const pareceresDaParte = {};
        for (const [sn, p] of Object.entries(v.pareceres || {}))
          if (snsDaParte.has(sn)) pareceresDaParte[sn] = p;
        const destino = `${CHAVE}.${escopo}.${data}.e${codEmpresa(parte.meta)}`;
        if (!localStorage.getItem(destino))
          localStorage.setItem(destino, JSON.stringify({
            meta: parte.meta, validacao: parte.validacao,
            solicitacoes: parte.solicitacoes, pareceres: pareceresDaParte, i: 0,
          }));
      }
      localStorage.removeItem(chave);
    }
  } catch (e) { /* modo privado ou entrada corrompida: segue sem migrar */ }
}

/**
 * Conferências do usuário para a lista: as cópias completas deste navegador
 * (e as que ficaram só em memória) mais as do índice que estão só no
 * servidor (20/10/2026: o navegador não guarda mais todas por completo).
 */
function lotesSalvos() {
  const out = [];
  const vistas = new Set();
  const prefixo = `${CHAVE}.${escopoUsuario()}.`;
  const chaves = [];
  for (let k = 0; k < localStorage.length; k++) chaves.push(localStorage.key(k));
  for (const c of memoria.keys()) if (!chaves.includes(c)) chaves.push(c);
  for (const chave of chaves) {
    if (!chave || !chave.startsWith(prefixo)) continue;
    try {
      const v = lerJSON(chave);
      out.push({ chave, meta: v.meta, data: v.meta?.dataInicio || "sem data",
                 empresa: nomeEmpresa(v.meta), total: v.solicitacoes.length,
                 feitos: Object.values(v.pareceres || {}).filter((p) => p.status).length,
                 aguardando: contarAguardando(v) });
      vistas.add(chave);
    } catch (e) { /* entrada corrompida: ignora */ }
  }
  for (const [base, r] of Object.entries(lerIndice())) {
    const chave = chaveDaBase(base);
    if (vistas.has(chave) || !r?.meta) continue;
    out.push({ chave, meta: r.meta, data: r.meta.dataInicio || "sem data",
               empresa: nomeEmpresa(r.meta), total: r.total || 0, feitos: r.feitos || 0,
               aguardando: r.aguardando || 0 });
  }
  const ord = (d) => (d || "").split("/").reverse().join("-");
  return out.sort((a, b) => ord(b.data).localeCompare(ord(a.data)) ||
                            a.empresa.localeCompare(b.empresa));
}

function carregar(chave, destino) {
  const v = lerJSON(chave);
  ultimoAberto = null; voltarAoCartao = false;   // empresa nova: Resumo abre no topo
  estado.dados = { meta: v.meta, validacao: v.validacao, solicitacoes: v.solicitacoes };
  estado.pareceres = v.pareceres || {};
  estado.removidas = v.removidas || [];
  lembrarBase();
  estado.itens = ordenar(v.solicitacoes);
  // retoma na primeira pendente; com tudo conferido, volta onde estava
  const pend = primeiroPendente();
  estado.i = pend >= 0 ? pend : Math.min(v.i || 0, estado.itens.length - 1);
  recalcularPoderes();   // o OTN pode ter mudado desde que este lote foi salvo
  irPara("revisao");
  render();
  // "Ver resumo" abre o relatório do dia direto; a tela de conferência fica
  // montada atrás, para o botão "Continuar conferindo" cair no lugar certo.
  if (destino === "resumo") mostrarResumo();
}

/* ------------------------------------------------------------------- utilidades */
/**
 * Ordem da conferência: forma de pagamento (ORDEM) e, dentro de cada forma,
 * S.N do menor para o maior.
 *
 * Pedido do Rocha em 09/10/2026: dentro de uma mesma forma (ex.: TED com as
 * S.N 01, 02 e 03) as solicitações apareciam fora de ordem (02, 01, 03). Duas
 * causas: (1) o critério dentro da forma era o VALOR, do maior para o menor,
 * e (2) um segundo passe empurrava as já conferidas para a frente das
 * pendentes, embaralhando de novo a sequência. Agora a ordem é fixa e só
 * depende do relatório; o "continuar de onde parou" passou a ser feito
 * posicionando na primeira pendente (ver primeiroPendente), não reordenando.
 *
 * S.N comparada como número (localeCompare numérico), para "9" vir antes de
 * "10" mesmo que algum relatório traga a S.N sem zeros à esquerda.
 */
const compararSn = (a, b) =>
  String(a.sn ?? "").localeCompare(String(b.sn ?? ""), "pt-BR", { numeric: true });
const ordenar = (ss) => [...ss].sort((a, b) => {
  const ta = ORDEM.indexOf(a.tipo), tb = ORDEM.indexOf(b.tipo);
  return (ta < 0 ? 99 : ta) - (tb < 0 ? 99 : tb) || compararSn(a, b);
});
/** Índice da primeira solicitação ainda sem status, na ordem acima (-1 se todas conferidas). */
const primeiroPendente = () => estado.itens.findIndex((s) => !estado.pareceres[s.sn]?.status);

const feitos = () => estado.itens.filter((s) => estado.pareceres[s.sn]?.status).length;

/**
 * Troca de tela e ajusta o "voltar" do cabeçalho.
 *
 * O voltar é de UM passo: do resumo ou da conferência volta-se para a tela do
 * relatório (onde estão as conferências salvas) e só de lá se sai para o
 * NOCTUS. Sair do módulo inteiro no meio de uma conferência era saída demais
 * para um clique só.
 */
/**
 * Logo da empresa conferida, no cabeçalho (pedido do Rocha, 28/12/2026).
 * Quem decide é o código oficial (o mesmo de contas.js), que não depende de como
 * o SCK escreve o nome. Empresa sem arquivo de logo mostra o nome curto em texto.
 */
const NOME_CURTO_POR_CODIGO = {
  "13": "PRAIA VERDE", "15": "MOMENTUM", "16": "SLIM", "26": "M3", "27": "ABRASMA",
  "28": "REALIZA", "30": "KASIL", "40": "RVM", "70": "M5", "90": "IRM",
  "91": "POSTO PLAZA", "95": "PICK MONEY", "96": "MMH",
};

/** Conferências antigas, salvas sem o código: reconhece por uma palavra do nome. */
const NOME_CURTO_POR_PALAVRA = [
  [/PRAIA VERDE/, "PRAIA VERDE"], [/MOMENTUM/, "MOMENTUM"], [/\bSLIM\b/, "SLIM"], [/\bM3\b/, "M3"],
  [/ABRASMA|ASSOCIACAO BRAS/, "ABRASMA"], [/REALIZA/, "REALIZA"], [/KASIL/, "KASIL"], [/\bRVM\b/, "RVM"],
  [/\bM5\b/, "M5"], [/\bIRM\b|INSTITUTO/, "IRM"], [/\bPOSTO\b/, "POSTO PLAZA"],
  [/PICK MONEY/, "PICK MONEY"], [/\bMMH\b/, "MMH"],
];

/** Arquivo em logos/ e se precisa do esfumaçado branco atrás (texto escuro). */
const LOGO_POR_NOME = {
  "ABRASMA": ["abrasma"], "IRM": ["irm", true], "KASIL": ["kasil", true], "M3": ["m3_assets", true],
  "M5": ["m5"], "MMH": ["mmh"], "MOMENTUM": ["momentum"], "PICK MONEY": ["pick_money"],
  "POSTO PLAZA": ["posto_plaza"], "PRAIA VERDE": ["praia_verde", true], "REALIZA": ["realiza"],
  "RVM": ["rvm", true], "SLIM": ["slim"],
};

function empresaCurta(meta, item) {
  const texto = String(item?.empresa || meta?.empresa || meta?.empresaNome || "").trim();
  const codigo = item?.empresaCodigo || (item?.empresa ? null : meta?.empresaCodigo) ||
                 (texto.match(/^(\d+)\s*-/) || [])[1];
  if (NOME_CURTO_POR_CODIGO[codigo]) return NOME_CURTO_POR_CODIGO[codigo];
  const limpo = texto.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase();
  const achado = NOME_CURTO_POR_PALAVRA.find(([re]) => re.test(limpo));
  // empresa fora da lista (ou não identificada): mostra o nome como veio, sem o código
  return achado ? achado[1] : texto.replace(/^\d+\s*-\s*/, "").toUpperCase();
}

/** Só aparece com uma empresa aberta (conferência ou resumo); some no envio e nas Configurações. */
function atualizarLogoTopo() {
  const el = $("topo-logo");
  if (!el) return;
  const aberta = (telaAtual === "revisao" || telaAtual === "resumo") && estado.dados;
  // conferência antiga com várias empresas juntas: vale a da solicitação na tela
  const item = telaAtual === "revisao" ? estado.itens?.[estado.i] : null;
  const nome = aberta ? empresaCurta(estado.dados.meta, item) : "";
  el.hidden = !nome;
  if (el.dataset.empresa === nome) return;   // mesma empresa: não recarrega a imagem
  el.dataset.empresa = nome;
  el.textContent = "";
  el.className = "topo-logo";
  if (!nome) return;
  // textContent e alt: o nome vem do arquivo do usuário, nunca vira HTML
  const emTexto = () => { el.className = "topo-logo sem-logo"; el.textContent = nome; };
  if (!Object.hasOwn(LOGO_POR_NOME, nome)) return emTexto();
  const [arquivo, halo] = LOGO_POR_NOME[nome];
  const img = new Image();
  img.alt = nome;
  img.onerror = () => { if (el.dataset.empresa === nome) emTexto(); };
  img.src = `../conferencia/logos/${arquivo}.png`;   // a homologação usa os mesmos arquivos
  if (halo) el.classList.add("halo");
  el.append(img);
}

function irPara(tela) {
  for (const t of ["upload", "revisao", "resumo", "config"])
    $("tela-" + t).classList.toggle("oculto", t !== tela);
  telaAtual = tela;
  atualizarLogoTopo();
  // Configurações valem para o NOCTUS inteiro: o cabeçalho diz "Configurações"
  // e o anúncio (exclusivo da Conferência) some. Pedido do Rocha, 21/10/2026.
  const emConfig = tela === "config";
  document.body.classList.toggle("em-config", emConfig);
  // O anúncio só aparece na tela de envio do relatório: ao abrir uma empresa
  // (revisão/resumo) ou as Configurações, o link some e, se o vídeo estiver
  // aberto, ele é pausado e fechado. Pedido do Rocha, 21/10/2026.
  document.body.classList.toggle("fora-upload", tela !== "upload");
  if (tela !== "upload") {
    const mv = $("anuncio-modal"), vv = $("anuncio-video");
    if (vv && !vv.paused) vv.pause();
    if (mv) mv.hidden = true;
  }
  const h1 = document.querySelector(".topo h1");
  if (h1) h1.textContent = emConfig ? "Configurações" : "Conferência de Pagamentos";
  document.title = `${emConfig ? "Configurações" : "Conferência de Pagamentos"} — NOCTUS`;
  if (tela === "upload") renderAvisoOtn();
  const a = $("voltar-topo");
  if (a) {
    a.textContent = tela === "upload" ? "Voltar" : "Voltar ao relatório";
    a.href = tela === "upload" ? "../#/" : "#";
    a.title = tela === "upload" ? "" : "Voltar para a tela do relatório";
  }
  window.scrollTo(0, 0);
}

let telaAtual = "upload";

/* ------------------------------------------------ mensagens de erro na tela */
/**
 * Pedido do Rocha (21/10/2026): erro técnico ("Failed to fetch", "HTTP 500",
 * "TypeError: …", mensagem crua do Supabase) nunca aparece na tela. Só passa
 * o texto escrito para o usuário — erros criados com avisoUsuario() aqui ou
 * marcados com `aviso: true` no parser (ex.: layout do relatório não
 * reconhecido, nada guardado para gerar planilha). Todo o resto vira uma
 * mensagem padrão que orienta a tentar de novo e, se continuar, procurar o
 * administrador. O detalhe técnico não aparece na tela: vai para o registro
 * de erros (noctus-erros.js → tabela erros_noctus no Supabase). Pedido do
 * Rocha, 22/10/2026: esse registro NÃO aparece em nenhuma tela do sistema —
 * só no painel do Supabase (Table Editor > erros_noctus), como um log.
 */
const MSG_FALHA_COMUNICACAO =
  "Falha de comunicação com o servidor. Tente novamente em instantes; se o problema continuar, contate o administrador.";
const MSG_FALHA_GERAL =
  "Ocorreu uma falha inesperada. Tente novamente; se o problema continuar, contate o administrador.";
function avisoUsuario(msg, tecnico = false) {
  const e = new Error(msg);
  e.aviso = true;
  e.tecnico = tecnico;   // aviso legível que ainda assim é falha técnica: vai para o registro
  return e;
}
/** Guarda o erro técnico no registro do NOCTUS (nunca derruba a tela). */
function registrarErro(e, oQueFalhou) {
  try { window.NoctusErros?.registrar(e, oQueFalhou); } catch { /* sem registro, segue */ }
}
/** Texto seguro para mostrar: "O que falhou. Orientação." */
function msgErro(e, oQueFalhou, padrao = MSG_FALHA_COMUNICACAO) {
  if (!e?.aviso || e.tecnico) registrarErro(e, oQueFalhou);
  if (e && e.aviso) return `${oQueFalhou}: ${e.message}`;
  return `${oQueFalhou}. ${padrao}`;
}

/* -------------------------------------------------------------- anúncio */
let anuncioPrimeiraVez = async () => {};
/**
 * "Assistir ao anúncio" (pedido do Rocha em 21/10/2026): abre o vídeo do
 * NOCTUS numa janela por cima da tela. Há duas versões na pasta conferencia/:
 * deitada (16:9, anuncio-noctus-h.mp4) para telas largas e em pé (9:16) para
 * celular, e a janela usa a que combina com a tela, para o vídeo ocupar o
 * quadro inteiro sem faixas pretas. Se só uma estiver publicada, usa essa.
 * O botão só aparece quando pelo menos uma existe no site, e o vídeo só é
 * baixado quando a pessoa clica. Fecha no ✕, no Esc ou clicando fora, e
 * sempre para o som ao fechar.
 */
function ligarAnuncio() {
  const btn = $("btn-anuncio"), modal = $("anuncio-modal"), video = $("anuncio-video"), erro = $("anuncio-erro");
  if (!btn || !modal || !video) return;
  const caixa = modal.querySelector(".anuncio-caixa");
  const fontes = { h: video.dataset.horizontal, v: video.dataset.vertical };
  const existe = {};
  // pergunta só o cabeçalho de cada arquivo (não baixa o vídeo)
  for (const k of ["h", "v"]) {
    if (!fontes[k]) continue;
    fetch(fontes[k], { method: "HEAD", cache: "no-store" })
      .then((r) => { if (r.ok) { existe[k] = true; btn.hidden = false; } }).catch(() => {});
  }
  // Pedido do Rocha (22/10/2026): vídeo mais lento. O anúncio novo (31 s, com o
  // logotipo na abertura) já vem 20% mais lento no próprio arquivo e toca a 1×.
  // O antigo (24 s) toca a 0,8× — vale enquanto o arquivo novo não sobe ao
  // GitHub. O navegador mantém o tom da trilha (preservesPitch).
  const VELOCIDADE_ANUNCIO_ANTIGO = 0.8;
  const aplicarVelocidade = () => {
    const vel = video.duration && video.duration < 28 ? VELOCIDADE_ANUNCIO_ANTIGO : 1;
    video.defaultPlaybackRate = vel;
    video.playbackRate = vel;
    video.preservesPitch = true;
  };
  aplicarVelocidade();
  video.addEventListener("loadedmetadata", aplicarVelocidade);   // trocar o arquivo volta a velocidade ao padrão
  let antes = null;
  const somBtn = $("anuncio-som");
  const fechar = () => {
    if (modal.hidden) return;
    video.pause();
    modal.hidden = true;
    document.removeEventListener("keydown", tecla);
    if (antes) antes.focus();
  };
  const tecla = (e) => { if (e.key === "Escape") fechar(); };
  const abrir = (automatico) => {
    const quer = innerWidth >= innerHeight ? "h" : "v";
    const usa = existe[quer] ? quer : (quer === "h" ? "v" : "h");
    caixa.classList.toggle("h", usa === "h");
    if (video.dataset.atual !== usa) { video.src = fontes[usa]; video.dataset.atual = usa; }
    antes = document.activeElement;
    erro.hidden = true;
    modal.hidden = false;
    document.addEventListener("keydown", tecla);
    video.currentTime = 0;
    aplicarVelocidade();
    video.muted = false;
    if (somBtn) somBtn.hidden = true;
    const p = video.play();                       // no clique, o navegador libera o som
    if (p && p.catch) p.catch((e) => {
      // abertura automática: sem um clique antes, o navegador só deixa tocar
      // sem som. Toca mudo e mostra "Ativar som" por cima do vídeo.
      if (e?.name !== "NotAllowedError") return;
      video.muted = true;
      video.play().catch(() => {});
      if (somBtn && automatico) somBtn.hidden = false;
    });
    $("anuncio-fechar").focus();
  };
  btn.onclick = () => abrir(false);
  if (somBtn) somBtn.onclick = () => { video.muted = false; somBtn.hidden = true; video.play().catch(() => {}); };
  video.onvolumechange = () => { if (!video.muted && somBtn) somBtn.hidden = true; };
  anuncioPrimeiraVez = async () => {
    // Pedido do Rocha (21/10/2026): o anúncio abre sozinho no PRIMEIRO acesso
    // de cada usuário ao módulo, uma vez só. "Já viu" fica no servidor (junto
    // com o tema), então abrir em outro computador não repete. Espera a
    // resposta do servidor (até 5 s) antes de decidir, para não repetir para
    // quem viu em outra máquina; sem login, não abre (não há a quem atribuir).
    if (!sessaoAtual()) return;
    await Promise.race([prefsCarregadas, new Promise((r) => setTimeout(r, 5000))]);
    if (lerPrefsLocais().anuncioVisto) return;
    for (let i = 0; i < 25 && !existe.h && !existe.v; i++) await new Promise((r) => setTimeout(r, 200));
    if (!existe.h && !existe.v) return;            // vídeo não publicado: não marca como visto
    if (telaAtual !== "upload" || !modal.hidden) return;   // já entrou em outra tela: não interrompe
    mudarPrefs({ anuncioVisto: true });            // marca antes de tocar: fechar cedo também conta
    abrir(true);
  };
  $("anuncio-fechar").onclick = fechar;
  modal.onclick = (e) => { if (e.target === modal) fechar(); };
  video.onerror = () => { erro.hidden = false; };
  video.onended = () => { video.currentTime = 0; };
}

function ligarVoltar() {
  const a = $("voltar-topo");
  if (!a) return;
  a.onclick = (e) => {
    if (telaAtual === "upload") return;   // deixa o link levar ao NOCTUS
    e.preventDefault();
    if (telaAtual === "config") { fecharConfig(); return; }
    irPara("upload");
    renderRetomar();                      // os contadores mudaram desde que saiu daqui
  };
}

/* -------------------------------------------------------------------- configurações */
/**
 * Tela de configurações do módulo. Hoje só o OTN mora aqui, mas é o lugar de
 * qualquer parâmetro que o conferente precise ajustar sem mexer no código.
 */
let telaAntesConfig = "upload";
/** true quando as Configurações foram abertas direto da tela inicial do NOCTUS
 *  (botão Configurações no painel), não de dentro do módulo. */
let configAbertaViaHome = false;

function abrirConfig() {
  if (telaAtual !== "config") telaAntesConfig = telaAtual;
  // Desde 16/10/2026 todo usuário abre Configurações (para escolher o tema),
  // mas OTN e lista de usuários continuam só do administrador.
  const admin = ehAdmin(), principal = ehAdminPrincipal();
  document.querySelectorAll("#tela-config .so-admin").forEach((el) => el.classList.toggle("oculto", !admin));
  document.querySelectorAll("#tela-config .so-principal").forEach((el) => el.classList.toggle("oculto", !principal));
  renderAparencia();
  $("cfg-msg").innerHTML = "";
  if (admin) {
    // O mês de referência volta SEMPRE pro mês corrente ao abrir (pedido do
    // Rocha: "sempre que atualizar o mês ele atualiza sozinho para o mês atual"),
    // e o valor mostrado é o vigente nele — assim basta corrigir o número.
    carregarMesNaConfig(mesAtual());
    fecharPopsOtn();
  }
  if (principal && !secaoOculta("usuarios")) carregarUsuarios();
  if (principal && $("cfg-copia-msg")) { renderCopiaInfo(); $("cfg-copia-msg").innerHTML = ""; }
  irPara("config");
  if (configAbertaViaHome) {
    const a = $("voltar-topo");
    if (a) { a.textContent = "Voltar"; a.title = "Voltar para o NOCTUS"; }
  }
}

/**
 * Volta pra tela de onde as configurações foram abertas, já redesenhada — ou,
 * se vieram direto da tela inicial do NOCTUS, volta pra lá em vez de cair
 * dentro do módulo.
 */
function fecharConfig() {
  if (configAbertaViaHome) { window.location.href = "../#/"; return; }
  const destino = telaAntesConfig;
  irPara(destino);
  if (destino === "upload") renderRetomar();
  else if (destino === "resumo") mostrarResumo();
  else if (estado.dados) render();
}

/**
 * Recalcula o apontamento de poder de todas as solicitações com o OTN vigente.
 *
 * O apontamento fica em `alertaPoder`, separado dos `alertas` que vêm do
 * parser: assim, quando o OTN muda, dá pra refazer só essa conta sem reler o
 * PDF e sem duplicar apontamento nenhum.
 */
const LIMITE_OTN_UNICO = 10;

/**
 * Calcula (e grava em cada solicitação) o apontamento de poder e o de 10 OTN
 * único, pro par (meta, solicitacoes) dado — função pura, sem depender de
 * `estado`, pra poder rodar também sobre um pedaço dividido de um Excel
 * multiempresa (processarMultiEmpresa/migrarChaves) ANTES dele existir em
 * `estado.dados`. `recalcularPoderes()` abaixo é só o atalho pro caso normal
 * (a conferência atualmente aberta em `estado`).
 */
function calcularPoderes(meta, solicitacoes) {
  const otn = otnAtual();
  for (const s of solicitacoes) {
    // PDF: um empresaCodigo só, do documento inteiro. Excel (pode trazer
    // várias empresas juntas — ver parseRelatorioExcel): cada solicitação
    // já carrega o SEU empresaCodigo, quando a conta bancária do bloco foi
    // reconhecida em contas.js E a empresa já tem código confirmado ali
    // (ainda não é o caso de todas — ver ATENÇÃO em contas.js); usa esse
    // quando existir, cai para o do documento quando não (PDF, ou Excel de
    // uma empresa só). Sem nenhum dos dois, verificarPoder devolve null
    // sozinho (empresa sem relação de poderes carregada) — não precisa de
    // tratamento especial aqui.
    const empresaCodigo = s.empresaCodigo || meta.empresaCodigo;
    // sem a relação de poderes (servidor fora do ar), o apontamento já salvo é MANTIDO: apagar pareceria "poder ok".
    // Relatório novo nem chega aqui sem ela (ver processar).
    if (cadastrosProntos())
      s.alertaPoder = verificarPoder(empresaCodigo, s.competente, s.poder, s.valor, otn);
    s.alerta10otn = s.valor > otn * LIMITE_OTN_UNICO
      ? "Solicitação ultrapassa a 10 OTN" : null;
  }
  // Duplicidade de pagamento (mesmo favorecido + valor, na mesma empresa), além da de NF do parser.
  // Recalculada a cada abertura/importação, então vale também para conferências já salvas.
  aplicarDuplicidades(solicitacoes);
}

function recalcularPoderes() {
  if (!estado.dados) return;
  calcularPoderes(estado.dados.meta, estado.dados.solicitacoes);
}

/**
 * Lista de usuários cadastrados (só o administrador vê). Duas travas: a tela já
 * só abre para ehAdmin(), e aqui o servidor confirma o dono do token antes de
 * buscar os dados (adminConfirmadoNoServidor). O e-mail não é mostrado: nos
 * cadastros pelo site ele é gerado pelo sistema (usuario@noctus.app) e não
 * serve pra nada na conferência.
 */
async function carregarUsuarios(aviso) {
  const caixa = $("cfg-usuarios-lista");
  if (!caixa) return;
  caixa.innerHTML = `<p class="sub">Carregando usuários...</p>`;
  if (!(await adminConfirmadoNoServidor())) {
    caixa.innerHTML = `<div class="alerta erro">Não foi possível confirmar o administrador no servidor.
      Saia e entre de novo no NOCTUS para ver os usuários.</div>`;
    return;
  }
  try {
    const r = await fetch(
      `${SB_URL}/rest/v1/usuarios_noctus?select=username,display_name,roles,created_at,aprovado&order=created_at.asc`,
      { headers: { apikey: SB_KEY, Authorization: `Bearer ${sessaoAtual().accessToken}` } });
    if (!r.ok) throw new Error(`HTTP ${r.status}`);
    const lista = await r.json();
    if (!Array.isArray(lista)) throw new Error("resposta inesperada");
    renderUsuarios(lista, aviso);
  } catch (e) {
    caixa.innerHTML = `<div class="alerta erro">${escAnexo(msgErro(e, "Não consegui carregar os usuários"))}</div>`;
  }
}

/**
 * Desenha a tabela. Excluir é em duas etapas, na própria linha ("Excluir" ->
 * "Confirmar / Cancelar"), sem janela do navegador: apagar a conta também apaga
 * os anexos da pessoa e não tem volta.
 *
 * Pedido do Rocha em 16/10/2026: clicar no perfil (Administrador/Usuário) de
 * alguém troca o perfil, também com confirmação na própria linha. Administrador
 * pode mexer no OTN; gerenciar usuários continua só com o principal (o Rocha).
 * A conta do principal não tem botão: não muda de perfil nem é excluída. Um
 * administrador também não é excluído direto — volta a Usuário antes.
 * `confirmando` é o usuário pedindo confirmação de exclusão, ou "perfil:<usuário>"
 * quando é troca de perfil.
 */
function renderUsuarios(lista, aviso, confirmando, ocupado) {
  const caixa = $("cfg-usuarios-lista");
  const linhas = lista.map((u) => {
    const adm = Array.isArray(u.roles) && u.roles.includes("admin");
    const principal = String(u.username || "").trim().toLowerCase() === ADMIN_USUARIO;
    const nome = escAnexo(u.display_name || u.username);
    const usr = escAnexo(u.username);
    const data = u.created_at ? new Date(u.created_at).toLocaleDateString("pt-BR") : "";
    const rotulo = adm ? "Administrador" : "Usuário";
    const novo = adm ? "Usuário" : "Administrador";
    let acao = "";
    const liberado = adm || u.aprovado === true;
    if (confirmando === "acesso:" + u.username) {
      acao = ocupado
        ? `<span class="sub">Alterando...</span>`
        : `<span class="usuarios__confirma">${liberado ? "Bloquear" : "Liberar"} os dados da empresa para ${nome}?
            <button type="button" class="botao primario pequeno" data-usr-acao="confirmar-acesso" data-usr="${usr}" data-liberar="${liberado ? "nao" : "sim"}">Confirmar</button>
            <button type="button" class="botao fantasma pequeno" data-usr-acao="cancelar">Cancelar</button></span>`;
    } else if (confirmando === "perfil:" + u.username) {
      acao = ocupado
        ? `<span class="sub">Alterando...</span>`
        : `<span class="usuarios__confirma">Tornar ${nome} ${novo}?
            <button type="button" class="botao primario pequeno" data-usr-acao="confirmar-perfil" data-usr="${usr}" data-perfil="${adm ? "user" : "admin"}">Confirmar</button>
            <button type="button" class="botao fantasma pequeno" data-usr-acao="cancelar">Cancelar</button></span>`;
    } else if (!adm) {
      if (confirmando === u.username) {
        acao = ocupado
          ? `<span class="sub">Excluindo...</span>`
          : `<span class="usuarios__confirma">Excluir ${nome}?
              <button type="button" class="botao perigo pequeno" data-usr-acao="confirmar" data-usr="${usr}">Confirmar</button>
              <button type="button" class="botao fantasma pequeno" data-usr-acao="cancelar">Cancelar</button></span>`;
      } else {
        acao = `<button type="button" class="botao fantasma pequeno usuarios__excluir" data-usr-acao="excluir"
                  data-usr="${usr}" aria-label="Excluir usuário ${nome}">Excluir</button>`;
      }
    }
    const perfil = principal
      ? `<span class="usuarios__perfil usuarios__perfil--adm" title="Administrador principal: não pode ser alterado">Administrador</span>`
      : `<button type="button" class="usuarios__perfil usuarios__perfil--botao${adm ? " usuarios__perfil--adm" : ""}"
           data-usr-acao="perfil" data-usr="${usr}" title="Clique para tornar ${novo}"
           aria-label="Perfil de ${nome}: ${rotulo}. Clique para tornar ${novo}">${rotulo}<span aria-hidden="true" class="usuarios__perfil-seta">⇄</span></button>`;
    // 28/12/2026: quem se cadastra só lê contas, poderes, CNPJs e valores de remessa depois de liberado aqui
    const acesso = adm
      ? `<span class="usuarios__perfil usuarios__perfil--adm" title="Administrador sempre tem acesso">Liberado</span>`
      : `<button type="button" class="usuarios__perfil usuarios__perfil--botao${liberado ? " usuarios__perfil--adm" : ""}"
           data-usr-acao="acesso" data-usr="${usr}" title="Clique para ${liberado ? "bloquear" : "liberar"}"
           aria-label="Acesso de ${nome} aos dados da empresa: ${liberado ? "liberado" : "pendente"}. Clique para ${liberado ? "bloquear" : "liberar"}">${liberado ? "Liberado" : "Pendente"}<span aria-hidden="true" class="usuarios__perfil-seta">⇄</span></button>`;
    return `<tr><td>${nome}</td>
      <td class="usuarios__user">${usr}</td>
      <td>${perfil}</td>
      <td>${acesso}</td>
      <td>${escAnexo(data)}</td>
      <td class="usuarios__acao">${acao}</td></tr>`;
  }).join("");
  caixa.innerHTML = `${aviso ? `<div class="alerta usuarios__aviso ${aviso.erro ? "erro" : "ok"}" role="status">${escAnexo(aviso.texto)}
      <button type="button" class="alerta__x" data-usr-aviso-x title="Dispensar" aria-label="Dispensar mensagem">✕</button></div>` : ""}
    <table class="usuarios-tabela">
      <thead><tr><th>Nome</th><th>Usuário</th><th>Perfil</th><th>Acesso aos dados</th><th>Cadastro</th><th></th></tr></thead>
      <tbody>${linhas}</tbody></table>
    <p class="sub">${lista.length} ${lista.length === 1 ? "usuário cadastrado" : "usuários cadastrados"}.
      Clique no perfil ou no acesso de alguém para alterá-lo. Cadastro novo nasce com acesso pendente.</p>`;
  caixa.onclick = async (ev) => {
    if (ev.target.closest("[data-usr-aviso-x]")) { caixa.querySelector(".usuarios__aviso")?.remove(); return; }
    const b = ev.target.closest("[data-usr-acao]");
    if (!b) return;
    const a = b.dataset.usrAcao, usr = b.dataset.usr;
    if (a === "excluir") return renderUsuarios(lista, null, usr);
    if (a === "perfil") return renderUsuarios(lista, null, "perfil:" + usr);
    if (a === "acesso") return renderUsuarios(lista, null, "acesso:" + usr);
    if (a === "confirmar-acesso") {
      renderUsuarios(lista, null, "acesso:" + usr, true);
      return carregarUsuarios(await alterarAcesso(usr, b.dataset.liberar === "sim"));
    }
    if (a === "cancelar") return renderUsuarios(lista);
    if (a === "confirmar") {
      renderUsuarios(lista, null, usr, true);
      const res = await excluirUsuario(usr);
      return carregarUsuarios(res);
    }
    if (a === "confirmar-perfil") {
      renderUsuarios(lista, null, "perfil:" + usr, true);
      const res = await alterarPerfil(usr, b.dataset.perfil);
      return carregarUsuarios(res);
    }
  };
}

/** Pede ao servidor (noctus-admin-usuarios) a troca de perfil; ele confere de novo quem pede. */
async function alterarPerfil(username, perfil) {
  try {
    const r = await fetch(`${SB_URL}/functions/v1/noctus-admin-usuarios`, {
      method: "POST",
      headers: { apikey: SB_KEY, Authorization: `Bearer ${sessaoAtual().accessToken}`, "Content-Type": "application/json" },
      body: JSON.stringify({ acao: "perfil", username, perfil }),
    });
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.ok) return { erro: true, texto: j.error || `Não foi possível alterar o perfil (HTTP ${r.status}).` };
    return { texto: `Perfil alterado para ${perfil === "admin" ? "Administrador" : "Usuário"}. Vale a partir do próximo login dessa pessoa.` };
  } catch {
    return { erro: true, texto: "Não foi possível alterar o perfil. Verifique a conexão e tente de novo." };
  }
}

/** Libera ou bloqueia, no servidor, a leitura dos cadastros da empresa (28/12/2026). Vale na hora: não precisa entrar de novo. */
async function alterarAcesso(username, aprovado) {
  const falha = { erro: true, texto: "Não foi possível alterar o acesso. Verifique a conexão e tente de novo." };
  try {
    const r = await fetch(`${SB_URL}/functions/v1/noctus-admin-usuarios`, {
      method: "POST",
      headers: { apikey: SB_KEY, Authorization: `Bearer ${sessaoAtual().accessToken}`, "Content-Type": "application/json" },
      body: JSON.stringify({ acao: "acesso", username, aprovado }),
    });
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.ok) return j.error ? { erro: true, texto: j.error } : falha;
    return { texto: aprovado ? "Acesso liberado. A pessoa precisa só recarregar a página." : "Acesso bloqueado." };
  } catch { return falha; }
}

/**
 * Cópia de segurança para guardar FORA do Supabase (pedido do Rocha, 22/10/2026).
 * A função noctus-copia-download (só o administrador principal, conferido no
 * servidor pelo token) lê as tabelas de TODOS os usuários e devolve um JSON
 * compactado. O arquivo vai para a pasta de downloads; a data fica nas
 * preferências (vale em qualquer computador) e, passados 30 dias, a seção avisa.
 * Por quê: o plano gratuito do Supabase não tem cópia restaurável, e a cópia
 * semanal automática (schema copia_seguranca) fica no mesmo projeto.
 */
const DIAS_AVISO_COPIA = 30;
function renderCopiaInfo() {
  const caixa = $("cfg-copia-info");
  if (!caixa) return;
  const ultima = lerPrefsLocais().ultimaCopia;
  const dias = ultima ? Math.floor((Date.now() - ultima) / 864e5) : null;
  const quando = ultima ? new Date(ultima).toLocaleString("pt-BR", { dateStyle: "short", timeStyle: "short" }) : "";
  const atrasada = dias === null || dias > DIAS_AVISO_COPIA;
  caixa.className = "copia-info" + (atrasada ? " copia-info--atrasada" : "");
  caixa.textContent = ultima
    ? `Última cópia baixada: ${quando} (${dias === 0 ? "hoje" : dias === 1 ? "há 1 dia" : `há ${dias} dias`}).` +
      (atrasada ? " Já passou de um mês: vale baixar uma nova." : "")
    : "Nenhuma cópia baixada ainda.";
}
async function baixarCopiaSeguranca() {
  const btn = $("cfg-copia-baixar"), msg = $("cfg-copia-msg");
  const rotulo = btn.textContent;
  btn.disabled = true; btn.textContent = "Gerando cópia…"; msg.innerHTML = "";
  try {
    const token = await tokenServidor();
    if (!token) { msg.innerHTML = `<div class="alerta erro">Sua sessão expirou. Entre de novo no NOCTUS e tente outra vez.</div>`; return; }
    const r = await fetch(`${SB_URL}/functions/v1/noctus-copia-download`, {
      method: "POST",
      headers: { apikey: SB_KEY, Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: "{}",
    });
    if (r.status === 401 || r.status === 403) {
      const j = await r.json().catch(() => ({}));
      msg.innerHTML = `<div class="alerta erro">${escAnexo(j.error || "Só o administrador principal pode baixar a cópia de segurança.")}</div>`;
      return;
    }
    if (!r.ok) throw new Error(`HTTP ${r.status}`);
    const blob = await r.blob();
    if (blob.size < 20) throw new Error("cópia vazia");   // gzip vazio/corrompido
    const nome = (r.headers.get("content-disposition") || "").match(/filename="([^"]+)"/)?.[1] ||
      `NOCTUS_copia_${new Date().toISOString().slice(0, 10)}.json.gz`;
    baixar(blob, nome);
    let resumo = {};
    try { resumo = JSON.parse(r.headers.get("x-noctus-resumo") || "{}"); } catch { /* sem resumo */ }
    const n = (k) => Number(resumo[k] || 0).toLocaleString("pt-BR");
    mudarPrefs({ ultimaCopia: Date.now() });
    renderCopiaInfo();
    msg.innerHTML = `<div class="alerta ok"><b>Cópia baixada:</b> ${escAnexo(nome)}
      (${(blob.size / 1024 / 1024).toFixed(1).replace(".", ",")} MB) com ${n("conferencias_noctus")} conferências,
      ${n("conferencias_noctus_hist")} registros de auditoria, ${n("anexos_conferencia")} anexos (só o registro)
      e ${n("usuarios_noctus")} usuários. Mova o arquivo para a pasta da empresa.</div>`;
  } catch (e) {
    registrarErro(e, "cópia de segurança (download)");
    msg.innerHTML = `<div class="alerta erro">${MSG_FALHA_COMUNICACAO}</div>`;
  } finally {
    btn.disabled = false; btn.textContent = rotulo;
  }
}

/**
 * Pede ao servidor (função noctus-admin-usuarios) para excluir o usuário. Não dá
 * pra fazer daqui: apagar a conta de acesso e os arquivos exige a chave de
 * serviço, que nunca fica no navegador. O servidor confere de novo que quem
 * pede é o administrador e recusa excluir a conta do próprio administrador.
 */
async function excluirUsuario(username) {
  try {
    const r = await fetch(`${SB_URL}/functions/v1/noctus-admin-usuarios`, {
      method: "POST",
      headers: { apikey: SB_KEY, Authorization: `Bearer ${sessaoAtual().accessToken}`, "Content-Type": "application/json" },
      body: JSON.stringify({ acao: "excluir", username }),
    });
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.ok) return { erro: true, texto: j.error || `Não foi possível excluir (HTTP ${r.status}).` };
    const n = j.anexosRemovidos || 0;
    return { texto: `Usuário excluído${n ? `, com ${n} ${n === 1 ? "anexo" : "anexos"}` : ""}.` };
  } catch {
    return { erro: true, texto: "Não foi possível excluir. Verifique a conexão e tente de novo." };
  }
}

/**
 * Seletores do OTN. Não usam <select> nem <input type="month"> de propósito: a
 * lista que o navegador abre é desenhada pelo sistema operacional (fundo
 * branco, mês em minúsculas, "fevereiro de 2026" espremido no campo) e não dá
 * pra estilizar. Aqui são botões + um painel próprio, no tema escuro do módulo.
 */
function fecharPopsOtn() {
  for (const id of ["cfg-mes", "cfg-hist"]) {
    $(id + "-pop").classList.add("oculto");
    $(id + "-btn").setAttribute("aria-expanded", "false");
  }
}

function abrirPopOtn(id) {
  const jaAberto = !$(id + "-pop").classList.contains("oculto");
  fecharPopsOtn();
  if (jaAberto) return;
  if (id === "cfg-mes") renderMesPop(Number(($("cfg-mes").value || mesAtual()).slice(0, 4)));
  $(id + "-pop").classList.remove("oculto");
  $(id + "-btn").setAttribute("aria-expanded", "true");
}

/** Painel do mês de referência: ano com setas e grade de 12 meses. */
function renderMesPop(ano) {
  const hist = lerHistoricoOtn();
  const sel = $("cfg-mes").value, hoje = mesAtual();
  $("cfg-mes-pop").dataset.verAno = ano;
  $("cfg-mes-pop").innerHTML = `
    <div class="pop__topo">
      <button type="button" class="pop__nav" data-ano="-1" aria-label="Ano anterior">&#8249;</button>
      <strong>${ano}</strong>
      <button type="button" class="pop__nav" data-ano="1" aria-label="Próximo ano">&#8250;</button>
    </div>
    <div class="pop__meses">${MESES_ABR.map((nome, i) => {
      const ym = `${ano}-${String(i + 1).padStart(2, "0")}`;
      return `<button type="button" class="pop__mes${ym === sel ? " on" : ""}${ym === hoje ? " hoje" : ""}${ym in hist ? " tem" : ""}" data-ym="${ym}">${nome}</button>`;
    }).join("")}</div>
    <div class="pop__rodape">
      <span class="pop__legenda">Ponto = mês com OTN cadastrado</span>
      <button type="button" class="linkbtn" data-ym="${hoje}">Mês atual</button>
    </div>`;
}

/** Preenche o seletor "Consultar mês" com os meses cadastrados (mais recente primeiro). */
function renderHistoricoOtn(selecionado) {
  const hist = lerHistoricoOtn();
  const hoje = mesAtual();
  const vigenteDesde = Object.keys(hist).filter((m) => m <= hoje).sort().pop();
  const meses = Object.keys(hist).sort().reverse();
  const tag = (m) => m === vigenteDesde ? "vigente" : m > hoje ? "futuro" : "";
  $("cfg-hist-pop").innerHTML = meses.map((m) =>
    `<button type="button" class="pop__item${m === selecionado ? " on" : ""}" data-ym="${m}">
       <span class="pop__item-mes">${rotuloMes(m)}</span>
       <span class="pop__item-valor">R$ ${moeda(hist[m])}</span>
       <span class="pop__item-tag">${tag(m)}</span>
     </button>`).join("");
  // sem entrada exata pro mês escolhido (ex.: mês corrente ainda não atualizado)
  // não finge que há uma seleção
  $("cfg-hist-btn").innerHTML = selecionado in hist
    ? `<span>${rotuloMes(selecionado)}</span><span class="pop__item-valor">R$ ${moeda(hist[selecionado])}</span>`
    : `<span>Selecione um mês</span>`;
}

/**
 * Põe `ym` no campo de mês de referência e mostra o valor dele: o cadastrado
 * naquele mês, ou, se ainda não existe, o vigente, como ponto de partida.
 */
function carregarMesNaConfig(ym) {
  const hist = lerHistoricoOtn();
  $("cfg-mes").value = ym;
  $("cfg-mes-btn").textContent = rotuloMes(ym);
  $("cfg-otn").value = (ym in hist ? hist[ym] : otnVigenteEm(hist, ym)).toFixed(2);
  renderHistoricoOtn(ym);
}

/**
 * Grava o OTN de um mês. Recalcula os apontamentos de poder com o OTN VIGENTE
 * (o do mês corrente) — salvar um mês antigo ou futuro só mexe no histórico,
 * não no que vale hoje.
 */
function salvarOtn(v, ym) {
  if (!isFinite(v) || v <= 0) {
    $("cfg-msg").innerHTML =
      `<div class="alerta erro">Informe um valor de OTN maior que zero.</div>`;
    return;
  }
  if (!ehMesRef(ym)) {
    $("cfg-msg").innerHTML =
      `<div class="alerta erro">Informe o mês de referência (ex.: 2026-10).</div>`;
    return;
  }
  const hist = lerHistoricoOtn();
  const anterior = hist[ym];
  hist[ym] = Math.round(v * 100) / 100;
  gravarHistoricoOtn(hist);
  otnParaServidor();
  recalcularPoderes();
  if (estado.dados) salvar();
  carregarMesNaConfig(ym);
  renderAvisoOtn();
  const vigente = otnAtual();
  const nota = ym === mesAtual()
    ? `Os apontamentos de poder da conferência aberta foram recalculados.`
    : `Isto não altera o OTN em uso hoje (${rotuloMes(mesAtual())}: R$ ${moeda(vigente)}).`;
  $("cfg-msg").innerHTML =
    `<div class="alerta ok">OTN de ${rotuloMes(ym)} ${anterior === undefined ? "salvo" : "corrigido"}:
      R$ ${moeda(hist[ym])}. ${nota}</div>`;
}

/**
 * Aviso na tela inicial do módulo (só pro admin, único que mexe no OTN): a
 * partir do dia 1º de cada mês, enquanto o mês corrente não tiver valor
 * cadastrado, lembra de atualizar. Cobrir "do dia 1º até atualizar" — e não só
 * o dia 1º — é de propósito: quem não abre o sistema no dia 1º (fim de semana,
 * feriado) perderia o lembrete e conferiria o mês todo com o OTN velho.
 * "Manter" registra o mês com o valor vigente, pra quando o OTN não mudou.
 */
function renderAvisoOtn() {
  const caixa = $("aviso-otn");
  if (!caixa) return;
  const hist = lerHistoricoOtn();
  const hoje = mesAtual();
  if (!ehAdmin() || hoje in hist) { caixa.innerHTML = ""; return; }
  const vigente = otnVigenteEm(hist, hoje);
  const desde = Object.keys(hist).filter((m) => m <= hoje).sort().pop();
  caixa.innerHTML = `<div class="alerta">
      <strong>Atualize o valor do OTN de ${rotuloMes(hoje)}.</strong>
      Ainda está valendo R$ ${moeda(vigente)}${desde ? ` (de ${rotuloMes(desde)})` : " (padrão)"}.
      Os limites de poder são convertidos com esse valor.
      <div style="margin-top:.5rem;display:flex;gap:.8rem;flex-wrap:wrap">
        <button type="button" class="linkbtn" id="aviso-otn-atualizar">Atualizar agora</button>
        <button type="button" class="linkbtn" id="aviso-otn-manter">Manter R$ ${moeda(vigente)} em ${rotuloMes(hoje)}</button>
      </div></div>`;
  $("aviso-otn-atualizar").onclick = () => abrirConfig();
  $("aviso-otn-manter").onclick = () => {
    const h = lerHistoricoOtn();
    h[hoje] = vigente;
    gravarHistoricoOtn(h);
    otnParaServidor();
    renderAvisoOtn();
  };
}

function ligarConfig() {
  const abrir = $("btn-config");
  if (abrir) {
    if (!ehAdmin()) abrir.style.display = "none";
    else abrir.onclick = () => abrirConfig();
  }
  $("cfg-salvar").onclick = () =>
    salvarOtn(parseFloat(String($("cfg-otn").value).replace(",", ".")), $("cfg-mes").value);
  // trocar o mês de referência (ou escolher um da lista) já mostra o valor daquele mês
  $("cfg-mes-btn").onclick = (e) => { e.stopPropagation(); abrirPopOtn("cfg-mes"); };
  $("cfg-hist-btn").onclick = (e) => { e.stopPropagation(); abrirPopOtn("cfg-hist"); };
  $("cfg-mes-pop").onclick = (e) => {
    e.stopPropagation();
    const nav = e.target.closest(".pop__nav");
    if (nav) { renderMesPop(Number($("cfg-mes-pop").dataset.verAno) + Number(nav.dataset.ano)); return; }
    const mes = e.target.closest("[data-ym]");
    if (mes) { carregarMesNaConfig(mes.dataset.ym); fecharPopsOtn(); }
  };
  $("cfg-hist-pop").onclick = (e) => {
    e.stopPropagation();
    const mes = e.target.closest("[data-ym]");
    if (mes) { carregarMesNaConfig(mes.dataset.ym); fecharPopsOtn(); }
  };
  document.addEventListener("click", fecharPopsOtn);
  document.addEventListener("keydown", (e) => { if (e.key === "Escape") fecharPopsOtn(); });
  // "Restaurar padrão": grava o padrão (130,30) NO MÊS mostrado — não apaga
  // histórico, e dá pra desfazer só regravando o valor certo.
  $("cfg-padrao").onclick = () => salvarOtn(OTN_PADRAO, $("cfg-mes").value || mesAtual());
  $("cfg-usuarios-atualizar").onclick = () => carregarUsuarios();
  const btnCopia = $("cfg-copia-baixar");   // defensivo: o JS pode ir ao ar antes do HTML
  if (btnCopia) btnCopia.onclick = () => baixarCopiaSeguranca();
  document.querySelectorAll("#cfg-aparencia [data-tema]").forEach((b) => {
    b.onclick = () => { mudarPrefs({ tema: b.dataset.tema }); renderAparencia(); };
  });
  $("cfg-aviso-salvo").onchange = (e) => {
    mudarPrefs({ avisoSalvoOculto: !e.target.checked });
    if (estadoSync) statusSync(estadoSync);
  };
  $("cfg-concluir").onclick = () => fecharConfig();
}

/* ------------------------------------------------------------------------ upload */
function ligarUpload() {
  const solta = $("solta"), input = $("arquivo");
  solta.onclick = () => input.click();
  solta.ondragover = (e) => { e.preventDefault(); solta.classList.add("ativa"); };
  solta.ondragleave = () => solta.classList.remove("ativa");
  solta.ondrop = (e) => {
    e.preventDefault(); solta.classList.remove("ativa");
    if (e.dataTransfer.files[0]) processar(e.dataTransfer.files[0]);
  };
  input.onchange = () => input.files[0] && processar(input.files[0]);

  renderRetomar();
}

/** Quais dias estão expandidos na lista de conferências salvas (data -> aberto). */
const diasAbertos = {};

/**
 * Ocultação por idade (pedido do Rocha em 06/10/2026, "continuamos na
 * segurança"): conferências de dias com mais de DIAS_VISIVEIS dias saem da
 * lista da tela inicial, pra quem passa atrás da tela não ver o histórico todo.
 * É só OCULTAÇÃO: nada é apagado (continuam no navegador, no "Relatório geral"
 * e acessíveis pelo link "Mostrar anteriores"). A escolha de mostrar vale
 * enquanto a aba viver e volta a ocultar ao recarregar, de propósito.
 */
const DIAS_VISIVEIS = 5;
let mostrarAntigos = false;

/** Idade, em dias corridos, de uma data "dd/mm/aaaa" até hoje (null se a data não for válida). */
function idadeEmDias(dataBR, hoje = new Date()) {
  const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(String(dataBR || ""));
  if (!m) return null;
  const dia = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  const base = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate());
  return Math.round((base - dia) / 86400000);
}

/**
 * Lista as conferências guardadas neste navegador.
 * `confirmando` é a chave do lote que está pedindo confirmação de remoção —
 * confirmação inline, e não confirm() nativo, que congela a página.
 */
function renderRetomar(confirmando) {
  const caixa = $("retomar");
  const salvos = lotesSalvos();
  renderRodapeGeral();
  if (!salvos.length) { caixa.classList.add("oculto"); caixa.innerHTML = ""; return; }
  caixa.classList.remove("oculto");

  // agrupa por dia, com as empresas daquele dia embaixo
  const dias = [];
  for (const l of salvos) {
    const ultimo = dias[dias.length - 1];
    if (ultimo && ultimo.data === l.data) ultimo.lotes.push(l);
    else dias.push({ data: l.data, lotes: [l] });
  }

  // dias com mais de DIAS_VISIVEIS dias ficam ocultos (data inválida/"sem data"
  // não dá pra medir a idade: fica à vista em vez de sumir sem explicação). O
  // dia que está pedindo confirmação de remoção nunca pode estar escondido.
  const antigo = (d) => { const n = idadeEmDias(d.data); return n !== null && n > DIAS_VISIVEIS; };
  const confirmandoAntigo = !!confirmando &&
    dias.some((d) => antigo(d) && d.lotes.some((l) => l.chave === confirmando));
  const veAntigos = mostrarAntigos || confirmandoAntigo;
  const ocultos = dias.filter(antigo);
  const visiveis = veAntigos ? dias : dias.filter((d) => !antigo(d));

  // o dia mais recente abre; os anteriores ficam recolhidos, senão a lista
  // cresce indefinidamente. A escolha do conferente vale enquanto a aba viver.
  visiveis.forEach((d, i) => {
    if (!(d.data in diasAbertos)) diasAbertos[d.data] = i === 0;
    // o dia que está pedindo confirmação de remoção não pode estar escondido
    if (confirmando && d.lotes.some((l) => l.chave === confirmando)) diasAbertos[d.data] = true;
  });

  const linha = (l) => l.chave === confirmando ? `
    <div class="lote lote--confirma">
      <span>Remover a conferência de <b>${escAnexo(l.empresa)}</b> em ${escAnexo(l.data)}?
        <span class="sub">${l.feitos ? `Os ${l.feitos} pareceres já dados serão perdidos.`
                                     : "Nenhum parecer foi dado nela."}</span></span>
      <span class="lote__acoes">
        <button class="botao fantasma" data-acao="cancelar">Cancelar</button>
        <button class="botao perigo" data-acao="remover" data-chave="${escAnexo(l.chave)}">Remover</button>
      </span>
    </div>` : `
    <div class="lote${l.feitos !== l.total ? "" : l.aguardando ? " lote--esclarecer" : " lote--completa"}">
      <span class="lote__id">${escAnexo(l.empresa)}
        <span class="sub">${l.feitos} de ${l.total} conferidas${
          l.aguardando ? ` · ${textoAguardando(l.aguardando)}` : ""}</span></span>
      <span class="lote__acoes">
        <button class="botao fantasma" data-acao="resumo" data-chave="${escAnexo(l.chave)}"
                title="Abrir o relatório de pareceres deste dia">Ver resumo</button>
        <button class="botao fantasma" data-acao="retomar" data-chave="${escAnexo(l.chave)}">Conferir</button>
        <button class="lote__x" data-acao="perguntar" data-chave="${escAnexo(l.chave)}"
                title="Remover esta conferência" aria-label="Remover esta conferência">✕</button>
      </span>
    </div>`;

  const rodapeAntigos = !ocultos.length ? "" : `
    <div class="antigos">
      <button class="linkbtn" data-acao="alternar-antigos">${veAntigos
        ? `Ocultar dias anteriores a ${DIAS_VISIVEIS} dias`
        : `Mostrar ${ocultos.length} ${ocultos.length === 1 ? "dia anterior" : "dias anteriores"}`}</button>
    </div>`;

  caixa.innerHTML =
    `<p class="sub" style="margin-bottom:.6rem">Conferências iniciadas:</p>` +
    (visiveis.length ? "" : `<p class="sub">Nenhuma conferência nos últimos ${DIAS_VISIVEIS} dias.</p>`) +
    visiveis.map((d) => {
      const aberto = diasAbertos[d.data];
      const pend = d.lotes.filter((l) => l.feitos < l.total).length;
      const esclarecer = d.lotes.reduce((n, l) => n + (l.aguardando || 0), 0);
      return `
      <div class="dia">
        <div class="dia__cab">
          <button class="dia__toggle" data-acao="alternar-dia" data-dia="${d.data}"
                  aria-expanded="${aberto}">
            <span class="dia__seta">${aberto ? "▾" : "▸"}</span>${d.data}
            <span class="sub">${d.lotes.length === 1 ? "1 empresa"
                                                     : d.lotes.length + " empresas"}${
              aberto ? "" : (pend ? ` · ${pend} em aberto` : esclarecer ? "" : " · tudo conferido") +
                           (esclarecer ? ` · ${textoAguardando(esclarecer)}` : "")}</span>
          </button>
          <button class="dia__imprimir" data-acao="imprimir-dia" data-dia="${d.data}"
                  title="Gerar planilha com o resumo das empresas de ${d.data}">Imprimir</button>
        </div>
        ${aberto ? d.lotes.map(linha).join("") : ""}
      </div>`;
    }).join("") + rodapeAntigos;

  caixa.querySelectorAll("button").forEach((b) => {
    b.onclick = () => {
      const { acao, chave, dia } = b.dataset;
      if (acao === "alternar-antigos") {
        mostrarAntigos = !mostrarAntigos;
        renderRetomar(confirmando);
        return;
      }
      if (acao === "alternar-dia") {
        diasAbertos[b.dataset.dia] = !diasAbertos[b.dataset.dia];
        renderRetomar(confirmando);
        return;
      }
      if (acao === "imprimir-dia") { imprimirDia(b, dia); return; }
      if (acao === "retomar") abrirLote(chave);
      else if (acao === "resumo") abrirLote(chave, "resumo");
      else if (acao === "perguntar") renderRetomar(chave);
      else if (acao === "cancelar") renderRetomar();
      else if (acao === "remover") {
        removerLocal(chave);
        marcarPendente(baseDaChave(chave), "excluir");   // remove também no servidor
        renderRetomar();
      }
    };
  });
}

/**
 * Divide um relatório em Excel com várias empresas juntas (dados.meta.
 * multiEmpresa) numa lista de pedaços — um por empresa —, cada um já no
 * mesmo formato {meta, solicitacoes, validacao} de um relatório de UMA
 * empresa só (PDF, ou Excel que já veio de uma empresa única). Pedido do
 * Rocha em 23/09/2026: antes, um Excel com N empresas virava UMA conferência
 * só ("Múltiplas empresas (...)"), com os pareceres de todas misturados —
 * ruim pra emitir parecer por empresa e pra bater com o jeito que o PDF
 * sempre funcionou (uma conferência por empresa). A validação de totais de
 * cada pedaço (validacaoPorEmpresa, calculada em parseRelatorioExcel a
 * partir do total IMPRESSO das contas bancárias daquela empresa) é real,
 * não a validação do documento inteiro repetida pra todas — ver o
 * comentário de somarBlocosImpressos em parser.js.
 *
 * Solicitações com conta de origem não cadastrada em contas.js (empresa não
 * identificada automaticamente) viram seu próprio pedaço, "Empresa não
 * identificada" — não desaparecem nem ficam misturadas dentro de nenhuma
 * empresa de verdade.
 */
function dividirPorEmpresa(dados) {
  const { meta, solicitacoes, validacaoPorEmpresa } = dados;

  // nome curto -> código de empresa: o primeiro que aparecer com código,
  // mesma regra que parseRelatorioExcel já usa pra montar o rótulo combinado.
  const codigoDoNome = new Map();
  for (const s of solicitacoes) {
    if (s.empresa && s.empresaCodigo && !codigoDoNome.has(s.empresa))
      codigoDoNome.set(s.empresa, s.empresaCodigo);
  }
  const rotuloDoNome = (nomeCurto) => rotuloEmpresa(codigoDoNome.get(nomeCurto)) || nomeCurto;

  const grupos = new Map(); // chave "" = sem empresa identificada
  for (const s of solicitacoes) {
    const chave = s.empresa || "";
    if (!grupos.has(chave)) grupos.set(chave, []);
    grupos.get(chave).push(s);
  }
  // ordem estável: empresas na ordem em que apareceram no arquivo, "sem
  // empresa" por último quando existir.
  const ordem = [...meta.empresas, ...(grupos.has("") ? [""] : [])];

  return ordem.filter((chave) => grupos.has(chave)).map((chave) => {
    const sols = grupos.get(chave);
    const semEmpresa = chave === "";
    const rotuloDaChave = (c) => (c === "" ? "Empresa não identificada" : rotuloDoNome(c));
    return {
      meta: {
        ...meta,
        empresa: rotuloDaChave(chave),
        empresaCodigo: semEmpresa ? null : (codigoDoNome.get(chave) || null),
        empresaNome: semEmpresa ? null : chave,
        empresas: semEmpresa ? [] : [chave],
        multiEmpresa: false,
      },
      solicitacoes: sols,
      validacao: validacaoPorEmpresa?.[chave] || dados.validacao,
    };
  });
}

/**
 * "Ver detalhes" da importação com várias empresas (refeito em 21/10/2026, a
 * pedido do Rocha: "está feio, deixe mais organizado, sem os números entre
 * parênteses"). Antes era uma frase corrida "EMPRESA (379 — 12 nova(s)); ...".
 * Agora é uma tabela: uma linha por empresa (maior primeiro), uma coluna por
 * número, traço quando é zero, total no fim. Quais S.N saíram não aparece
 * aqui (21/10/2026): isso se vê ao conferir a empresa.
 */
function tabelaResumoEmpresas(lista) {
  const e = (t) => String(t ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const n = (v) => (v ? v.toLocaleString("pt-BR") : "—");
  const ord = [...lista].sort((a, b) => b.total - a.total);
  const soma = (k) => ord.reduce((s, r) => s + (k === "sumiram" ? r.sumiram.length : r[k]), 0);
  const linhas = ord.map((r) => `
    <tr><td class="ue-nome">${e(r.nome)}</td><td data-r="Solicitações" data-c="Total">${n(r.total)}</td>
      <td data-r="Novas" class="${r.novas ? "ue-novo" : ""}">${n(r.novas)}</td>
      <td data-r="Alteradas" data-c="Alter." class="${r.alteradas ? "ue-alt" : ""}">${n(r.alteradas)}</td>
      <td data-r="Saíram" class="${r.sumiram.length ? "ue-saiu" : ""}">${n(r.sumiram.length)}</td></tr>`).join("");
  return `<div class="upload-empresas"><table>
    <thead><tr><th>Empresa</th><th>Solicitações</th><th>Novas</th><th>Alteradas</th><th>Saíram</th></tr></thead>
    <tbody>${linhas}</tbody>
    <tfoot><tr><td class="ue-nome">Total · ${ord.length} empresa${ord.length > 1 ? "s" : ""}</td><td data-r="Solicitações" data-c="Total">${n(soma("total"))}</td><td data-r="Novas">${n(soma("novas"))}</td><td data-r="Alteradas" data-c="Alter.">${n(soma("alteradas"))}</td><td data-r="Saíram">${n(soma("sumiram"))}</td></tr></tfoot>
  </table></div>`;
}

/**
 * Excel com várias empresas juntas: cada empresa vira (ou atualiza) a sua
 * PRÓPRIA conferência salva, mesclada com a que já estava em andamento pra
 * ela — mesma lógica de mesclar() de sempre, uma vez por empresa. Não abre
 * nenhuma automaticamente — não haveria uma escolha óbvia entre N empresas —
 * só salva todas e volta pra tela inicial, com a lista de "Conferências em
 * andamento" já mostrando cada uma separada.
 */
async function processarMultiEmpresa(dados) {
  const partes = dividirPorEmpresa(dados);
  const resumos = [];
  // Pedido do Rocha em 24/09/2026: quando o relatório novo sai com menos
  // solicitações do que o lote salvo (uma foi cancelada/removida no SCK
  // entre um upload e outro), isso NUNCA aparecia pro conferente neste
  // caminho (Excel com várias empresas): só novas/alteradas eram citadas por
  // empresa, sumida nenhuma. No caminho de empresa única (PDF ou Excel de
  // uma empresa só) esse aviso já existe (ver "aviso-mesclagem" em render());
  // aqui replica a mesma contagem, por auditoria — um parecer já dado que
  // some sem aviso é exatamente o tipo de coisa que não pode passar batido.
  //
  // Pedido do Rocha em 25/09/2026: além de avisar, a solicitação sumida que
  // JÁ tinha parecer não pode mais perder o motivo — mesclar() agora devolve
  // `removidas` (ver comentário da função), que cada empresa grava junto do
  // lote e a tela de Resumo lista à parte, fora dos totais/validação do
  // relatório atual.
  let atualizadas = 0;   // empresas que já tinham conferência salva (reenvio)
  for (const parte of partes) {
    // mesmo cálculo que um upload de empresa única já fazia antes de salvar
    // (recalcularPoderes) — sem isso, o apontamento de poder só apareceria
    // na planilha impressa depois que alguém abrisse ("Retomar") esta
    // empresa pelo menos uma vez.
    calcularPoderes(parte.meta, parte.solicitacoes);
    const chave = chaveLote(parte);
    // 20/10/2026: a cópia pode estar só no servidor; sem ela, um relatório
    // reenviado viraria conferência nova na tela, sem os pareceres já dados
    const anteriorObj = await garantirLocal(chave);
    const salvoAnterior = anteriorObj ? JSON.stringify(anteriorObj) : null;
    let pareceres = {}, removidas = [], merge = null;
    if (salvoAnterior) {
      const r = mesclar(JSON.parse(salvoAnterior), parte);
      pareceres = r.pareceres;
      removidas = r.removidas;
      merge = r;
      atualizadas++;
    }
    try {
      gravarLote(chave, {
        meta: parte.meta, validacao: parte.validacao,
        solicitacoes: parte.solicitacoes, pareceres, removidas, i: 0,
      }, salvoAnterior ? (JSON.parse(salvoAnterior).pareceres || {}) : {});
    } catch (e) { /* modo privado, cota cheia: esta empresa não persiste */ }
    resumos.push({
      nome: String(nomeEmpresa(parte.meta) || "").replace(/^\s*\d+\s*-\s*/, ""),   // sem o código "15 - "
      total: parte.solicitacoes.length,
      novas: merge ? merge.novas.length : 0,
      alteradas: merge ? merge.alteradas.length : 0,
      sumiram: merge ? merge.sumiram : [],
    });
  }

  // Pedido do Rocha em 23/09/2026: a mensagem antiga listava o detalhe de
  // TODAS as empresas na cara; o detalhe por empresa fica atrás de "Ver
  // detalhes", recolhido. Pedido do Rocha em 21/10/2026: o texto principal
  // fica só com "Relatório importado com sucesso" + quantas empresas — sem
  // instrução e sem aviso de solicitação que saiu (isso se vê ao conferir a
  // empresa, em "Removidas do relatório" no Resumo). Empresa que ainda não
  // tinha conferência salva conta como "processada"; empresa que já tinha
  // (o mesmo relatório enviado de novo, ou uma versão mais nova dele) conta
  // como "atualizada", porque ali houve mescla com os pareceres já dados.
  const novasEmp = partes.length - atualizadas;
  const qtd = (n, palavra) => `${n} ${n === 1 ? palavra : palavra.replace(/a$/, "as")}`;
  const contagem = !atualizadas
    ? `${qtd(novasEmp, "empresa")} ${novasEmp === 1 ? "processada" : "processadas"}`
    : !novasEmp
      ? `${qtd(atualizadas, "empresa")} ${atualizadas === 1 ? "atualizada" : "atualizadas"}`
      : `${qtd(novasEmp, "empresa")} ${novasEmp === 1 ? "processada" : "processadas"} e ${atualizadas} ${atualizadas === 1 ? "atualizada" : "atualizadas"}`;
  $("upload-msg").innerHTML = `<div class="alerta ok alerta--removivel">
    <b>Relatório importado com sucesso.</b> ${contagem}.
    <details class="upload-msg__detalhe"><summary>Ver detalhes</summary>${tabelaResumoEmpresas(resumos)}</details>
    <button class="alerta__x" id="btn-fecha-upload-msg" title="Dispensar">✕</button>
  </div>`;
  const btnFechaUpload = $("btn-fecha-upload-msg");
  if (btnFechaUpload) btnFechaUpload.onclick = () => { $("upload-msg").innerHTML = ""; };
  irPara("upload");
  renderRetomar();
}

/**
 * Aceita o relatório em PDF ou em Excel (.xlsx/.xls) — mesmo relatório,
 * dois formatos de exportação do SCK (ver comentário no topo de parser.js
 * para o porquê de preferir o Excel quando ele estiver disponível). Os
 * dois caminhos convergem no mesmo `dados` ({meta, solicitacoes,
 * validacao}) e dali pra baixo o fluxo é idêntico — exceto quando o Excel
 * traz várias empresas juntas, que se separa em várias conferências
 * (processarMultiEmpresa) em vez de virar uma só.
 */
/**
 * Pedido do Rocha em 15/10/2026: aceitar só o relatório em Excel. A leitura
 * de PDF (parseRelatorio, em parser.js) continua inteira no código, só fica
 * desligada aqui — para voltar a aceitar PDF basta ACEITA_PDF = true e
 * devolver "application/pdf,.pdf," ao accept do <input id="arquivo"> no
 * index.html.
 */
const ACEITA_PDF = false;

async function processar(arquivo) {
  const msg = $("upload-msg");
  const nome = arquivo.name.toLowerCase();
  const ehPdf = ACEITA_PDF && nome.endsWith(".pdf");
  const ehExcel = nome.endsWith(".xlsx") || nome.endsWith(".xls");
  if (!ehPdf && !ehExcel) {
    msg.innerHTML = nome.endsWith(".pdf")
      ? `<div class="alerta erro">No momento só o relatório em Excel (.xlsx) é aceito. Exporte o relatório de débito em Excel e envie de novo.</div>`
      : `<div class="alerta erro">Envie o relatório de débito em Excel (.xlsx).</div>`;
    return;
  }
  msg.innerHTML = `<div class="alerta">Lendo o relatório…</div>`;
  // 28/12/2026: contas, poderes e CNPJs do grupo vêm do banco. Sem eles o relatório NÃO é importado: a conferência sairia
  // sem os apontamentos de poder e de conta, com aparência de que está tudo certo.
  try { await carregarCadastros(servidor); } catch (e) {
    msg.innerHTML = `<div class="alerta erro">${escAnexo(msgErro(e, "O relatório não foi importado: não consegui carregar os cadastros da empresa"))}</div>`;
    return;
  }
  try {
    let dados;
    if (ehPdf) {
      dados = await parseRelatorio(new Uint8Array(await arquivo.arrayBuffer()), pdfjsLib);
    } else {
      await carregarSheetJS();
      dados = parseRelatorioExcel(await arquivo.arrayBuffer(), window.XLSX);
    }
    if (!dados.solicitacoes.length) {
      msg.innerHTML = `<div class="alerta erro">Nenhuma solicitação encontrada.
        O layout do relatório mudou?</div>`;
      return;
    }

    if (dados.meta.multiEmpresa) {
      await processarMultiEmpresa(dados);
      return;
    }

    msg.innerHTML = "";

    const salvoObj = await garantirLocal(chaveLote(dados));
    const salvo = salvoObj ? JSON.stringify(salvoObj) : null;
    estado.dados = dados;
    estado.i = 0;
    recalcularPoderes();

    if (salvo) {
      const r = mesclar(JSON.parse(salvo), dados);
      estado.pareceres = r.pareceres;
      estado.removidas = r.removidas;
      estado.mesclagem = r;
    } else {
      estado.pareceres = {};
      estado.removidas = [];
      estado.mesclagem = null;
    }
    // ordem fixa (forma de pagamento + S.N); com os pareceres já mesclados,
    // abre na primeira solicitação ainda pendente.
    estado.itens = ordenar(dados.solicitacoes);
    estado.i = Math.max(0, primeiroPendente());
    // base = pareceres de antes do relatório novo: os que mesclar() devolveu a
    // pendente contam como alteração (e vencem em outro computador)
    pareceresBase = salvo ? (JSON.parse(salvo).pareceres || {}) : {};
    salvar();
    irPara("revisao");
    render();
  } catch (e) {
    msg.innerHTML = `<div class="alerta erro">${escAnexo(msgErro(e, "Não consegui ler o relatório",
      "Confira se o arquivo é o relatório de débito exportado do SCK em Excel; se o problema continuar, contate o administrador."))}</div>`;
  }
}

/* -------------------------------------------------------------------- conferência */
function render() {
  const { validacao } = estado.dados;
  const m = estado.mesclagem;
  $("aviso-mesclagem").innerHTML =
    !m || (!m.novas.length && !m.alteradas.length && !m.sumiram.length && !m.reapareceram.length)
    ? ""
    : `<div class="alerta ok">
        <b>Relatório atualizado.</b> Seus pareceres foram mantidos.
        ${m.novas.length ? `${m.novas.length} solicitação(ões) nova(s).` : ""}
        ${m.alteradas.length ? `${m.alteradas.length} mudou/mudaram desde a última conferência
           e voltaram a pendente — o texto do parecer ficou guardado.` : ""}
        ${m.sumiram.length ? `${m.sumiram.length} que você já tinha conferido saiu/saíram do
           relatório: ${m.sumiram.join(", ")} — motivo e status ficam guardados em
           "Removidas do relatório", no Resumo.` : ""}
        ${m.reapareceram.length ? `${m.reapareceram.length} que tinha(m) sumido voltou/voltaram a
           aparecer: ${m.reapareceram.join(", ")} — o parecer anterior foi restaurado.` : ""}
        <button class="alerta__x" id="btn-fecha-mesclagem" title="Dispensar">✕</button>
      </div>`;
  if (m) {
    const x = $("btn-fecha-mesclagem");
    if (x) x.onclick = () => { estado.mesclagem = null; $("aviso-mesclagem").innerHTML = ""; };
  }

  const avisoTotais = validacao.confere ? "" : `
      <div class="alerta erro"><b>Atenção:</b> o que extraí não bateu com os totais impressos
        (${validacao.qtdExtraida} × ${validacao.qtdRelatorio} solicitações,
        R$ ${moeda(validacao.valorExtraido)} × R$ ${moeda(validacao.valorRelatorio)}).
        Confira o relatório antes de emitir o parecer.</div>`;

  // Só o Excel pode ter uma conta de origem que não bateu com contas.js (ver
  // parseRelatorioExcel, em parser.js). O aviso "veio de um Excel com N
  // empresas juntas" (contexto de origemMultiEmpresa, sem nenhuma ação
  // pendente) foi removido a pedido do Rocha em 25/09/2026 — mesmo com o ✕
  // pra dispensar (pedido dele em 23/09/2026), o "dispensado" só vivia na
  // memória da aba (estado.avisoOrigemDispensado), então voltava toda vez
  // que a conferência era reaberta (via "Retomar") ou a página recarregava —
  // virou incômodo em vez de contexto único. "Empresa não identificada"
  // continua de fora dessa remoção, de propósito: aponta solicitação(ões)
  // específica(s) sem conta cadastrada, isso é um risco de verdade (pode ser
  // poder mal conferido) e não deve sumir da tela sem o Rocha resolver.
  const meta = estado.dados.meta;
  let avisoExcel = "";
  if (meta?.formato === "excel") {
    const semEmpresa = estado.dados.solicitacoes.filter((x) => !x.empresa).length;
    if (semEmpresa)
      avisoExcel += `<div class="alerta erro">${semEmpresa} solicitação(ões) com conta de origem não cadastrada em contas.js
        — empresa não identificada automaticamente (veja o apontamento em cada uma).</div>`;
  }

  $("aviso-extracao").innerHTML = avisoTotais + avisoExcel;

  const s = estado.itens[estado.i];
  const total = estado.itens.length;
  $("rev-tipo").textContent = s.tipo;
  $("rev-contador").textContent = `solicitação ${estado.i + 1} de ${total} · ${feitos()} conferidas`;
  atualizarLogoTopo();
  $("rev-barra").style.width = (feitos() / total * 100).toFixed(1) + "%";

  const listaApont = apontamentosLista(s);
  const ocultosApont = alertasOcultosDe(s.sn);
  const visiveisApont = listaApont.filter((a) => !ocultosApont.includes(a));
  $("rev-alertas").innerHTML =
    visiveisApont.map((a) => `
      <div class="alerta alerta--removivel">
        <span>${escAnexo(a)}</span>
        <button type="button" class="alerta__x" data-remover-apont
                title="Remover este apontamento — some da tela, do resumo, da planilha e do relatório impresso">✕</button>
      </div>`).join("") +
    (ocultosApont.length
      ? `<div class="sub apont-ocultos">
           <button type="button" class="linkbtn" id="btn-restaurar-apont">Restaurar Observação</button>
         </div>`
      : "");
  $("rev-alertas").querySelectorAll("[data-remover-apont]").forEach((btn, i) => {
    btn.onclick = () => { ocultarApontamento(s.sn, visiveisApont[i]); render(); };
  });
  const btnRestaurarApont = $("btn-restaurar-apont");
  if (btnRestaurarApont) btnRestaurarApont.onclick = () => { restaurarApontamentos(s.sn); render(); };

  $("c-sn").textContent = s.sn;
  $("c-valor").textContent = "R$ " + moeda(s.valor);
  $("c-poder").textContent = s.poder || "—";
  $("c-solicitante").textContent = s.solicitante || "—";
  $("c-competente").textContent = s.competente || "—";
  $("c-favorecido").textContent =
    [s.favorecido, s.cpfCnpj].filter(Boolean).join("  ·  ") || "—";

  // Painel "Dados Bancários" — banco/agência/conta (ou, quando a solicitação
  // é PIX com uma chave não-bancária — CPF/CNPJ, e-mail, telefone, chave
  // aleatória —, a própria chave) do FAVORECIDO. Ver parser.js (comentário
  // no topo do arquivo e em COLUNAS.A) pro porquê de nem toda solicitação
  // ter esse dado: família B (DÉBITO EM CONTA/BOLETO) nunca tem, porque o
  // débito sai direto da mesma conta de origem. Fecha de novo a cada
  // solicitação — não guarda estado de aberto/fechado entre uma e outra.
  const temBanco = (s.banco || "").trim() && (s.agencia || "").trim() && (s.contaBancaria || "").trim();
  const temChavePix = (s.chavePix || "").trim();
  $("bloco-dados-bancarios").classList.toggle("oculto", !temBanco && !temChavePix);
  $("c-dados-bancarios").classList.add("oculto");
  $("btn-dados-bancarios").textContent = "▸ Dados Bancários";
  $("c-dados-bancarios").innerHTML = temBanco
    ? `Banco ${escAnexo(s.banco)} &nbsp;·&nbsp; Agência ${escAnexo(s.agencia)} &nbsp;·&nbsp; Conta ${escAnexo(s.contaBancaria)}`
    : temChavePix
      ? `Chave PIX: ${escAnexo(s.chavePix)}`
      : "";
  $("btn-dados-bancarios").onclick = () => {
    const agoraOculto = $("c-dados-bancarios").classList.toggle("oculto");
    $("btn-dados-bancarios").textContent = (agoraOculto ? "▸" : "▾") + " Dados Bancários";
  };

  $("c-destinacao").textContent = s.destinacao || "—";

  const p = estado.pareceres[s.sn] || {};
  for (const st of STATUS) $("st-" + st.id).checked = p.status === st.valor;
  $("rev-parecer").value = p.parecer || "";
  $("btn-anterior").disabled = estado.i === 0;
  $("btn-proxima").textContent =
    estado.i + 1 < total ? "Salvar e próxima" : "Salvar e finalizar";

  carregarAnexos();
}

function salvarAtual() {
  const s = estado.itens[estado.i];
  const st = document.querySelector('input[name="status"]:checked');
  const anterior = estado.pareceres[s.sn] || {};
  estado.pareceres[s.sn] = {
    status: st ? st.value : "",
    parecer: $("rev-parecer").value.trim(),
    ...(anterior.alertasOcultos?.length ? { alertasOcultos: anterior.alertasOcultos } : {}),
  };
  salvar();
}

function avancar(passo) {
  const novo = estado.i + passo;
  if (novo < 0 || novo >= estado.itens.length) return false;
  estado.i = novo; render(); return true;
}

function ligarRevisao() {
  $("btn-proxima").onclick = () => {
    salvarAtual();
    if (!avancar(1)) mostrarResumo();
  };
  $("btn-anterior").onclick = () => { salvarAtual(); avancar(-1); };
  $("btn-pular").onclick = () => { if (!avancar(1)) mostrarResumo(); };
  $("btn-resumo").onclick = () => { salvarAtual(); mostrarResumo(); };

  document.addEventListener("keydown", (e) => {
    if ($("tela-revisao").classList.contains("oculto")) return;
    const digitando = e.target.tagName === "TEXTAREA";
    if (+e.key >= 1 && +e.key <= STATUS.length && !digitando) {
      $("st-" + STATUS[+e.key - 1].id).checked = true; e.preventDefault();
    } else if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
      $("btn-proxima").click(); e.preventDefault();
    } else if (e.key === "ArrowRight" && !digitando) {
      salvarAtual(); avancar(1); e.preventDefault();
    } else if (e.key === "ArrowLeft" && !digitando) {
      salvarAtual(); avancar(-1); e.preventDefault();
    }
  });
}

/* ------------------------------------------------------------------------- resumo */
const APONTADAS = "@apontadas";   // valor de filtro que não colide com nome de forma de pagamento
/** Apontamentos do parser + o de poder, que é recalculado quando o OTN muda. */
const apontamentosLista = (s) =>
  [...(s.alertasDuplicidade || []), ...(s.alertas || []), ...(s.alertaPoder ? [s.alertaPoder] : []),
   ...(s.alerta10otn ? [s.alerta10otn] : [])];

/**
 * Apontamentos automáticos que o conferente removeu manualmente desta solicitação
 * (falso positivo, já esclarecido etc.). Ficam guardados junto do parecer e somem de
 * tudo — tela, resumo, planilha e relatório impresso —, não só da tela de revisão.
 */
const alertasOcultosDe = (sn) => estado.pareceres[sn]?.alertasOcultos || [];
const apontamentosVisiveis = (s) =>
  apontamentosLista(s).filter((a) => !alertasOcultosDe(s.sn).includes(a));
const temApontamento = (s) => apontamentosVisiveis(s).length > 0;
const apontamentosDe = (s) => apontamentosVisiveis(s).join(" · ");
/**
 * Apontamento de DUPLICIDADE (duplicidade.js) aparece só na tela (cartão e revisão): a planilha do Excel não o leva
 * (pedido do Rocha, 04/11/2026). Os demais apontamentos continuam indo para a planilha como antes.
 */
const apontamentosParaExcel = (s) =>
  apontamentosVisiveis(s).filter((a) => !(s.alertasDuplicidade || []).includes(a)).join(" · ");
/**
 * true se o sistema já gerou algum apontamento pra esta solicitação, mesmo
 * que o conferente tenha removido todos depois. Usado só no filtro "com
 * apontamento" do resumo, pra ainda ser possível localizar essas solicitações
 * — o texto do apontamento em si continua sumindo de tudo o mais quando
 * removido (tela, planilha, impresso).
 */
const temApontamentoOriginal = (s) => apontamentosLista(s).length > 0;

function ocultarApontamento(sn, texto) {
  const p = estado.pareceres[sn] || { status: "", parecer: "" };
  const atuais = p.alertasOcultos || [];
  if (atuais.includes(texto)) return;
  estado.pareceres[sn] = { ...p, alertasOcultos: [...atuais, texto] };
  salvar();
}

function restaurarApontamentos(sn) {
  const p = estado.pareceres[sn];
  if (!p || !(p.alertasOcultos || []).length) return;
  estado.pareceres[sn] = { ...p, alertasOcultos: [] };
  salvar();
}

const SEM_STATUS = "Sem conferir";
const statusDoItem = (s) => estado.pareceres[s.sn]?.status || SEM_STATUS;
/** A linha de filtro por status fica recolhida ou não, por escolha do conferente. */
const CHAVE_FILTRO_ST = "noctus.filtro-status";
const filtroStatusAberto = () => localStorage.getItem(CHAVE_FILTRO_ST) !== "oculto";
const CLASSE_STATUS = { Aprovado: "g", "Aguardando esclarecimentos": "b",
                        Recusado: "v", Complementar: "y", [SEM_STATUS]: "n" };

let filtro = null;         // forma de pagamento (ou apontadas)
let filtroStatus = null;   // status do parecer, combinado com o filtro acima
let busca = "";            // texto livre buscado na observação/destinação
/**
 * Pedido do Rocha (19/10/2026): "um botão para ocultar a partir de 5
 * solicitações, para não ficar o histórico extenso". A lista de pareceres
 * mostra só as LIMITE_LISTA primeiras; o resto fica atrás de "Mostrar todas".
 * Os cartões excedentes continuam no HTML, só escondidos por CSS
 * (.parecer--alem), por dois motivos: a impressão sai sempre completa (o
 * @media print reexibe), e a volta para o cartão aberto continua achando o
 * elemento mesmo que ele seja o 80º. Trocar de aba, de status ou digitar na
 * busca recolhe de novo: cada lista nova começa curta.
 *
 * Ajuste de 20/10/2026 (pedido do Rocha): o "aberto/recolhido" era um só para
 * tudo, então expandir a lista de uma empresa expandia a de qualquer outra
 * conferência aberta depois. Agora é guardado POR CONFERÊNCIA (chaveLote =
 * usuário + data + empresa): expandir a MOMENTUM não mexe na SLIM, nem em
 * outro dia da própria MOMENTUM. Fica só na memória da página — recarregar
 * volta tudo para 5, que é o padrão pedido.
 */
const LIMITE_LISTA = 5;
const listasAbertas = new Set();
const chaveDaLista = () => (estado.dados ? chaveLote(estado.dados) : "");
const listaCompleta = () => listasAbertas.has(chaveDaLista());
function definirListaCompleta(aberta) {
  if (aberta) listasAbertas.add(chaveDaLista());
  else listasAbertas.delete(chaveDaLista());
}
/**
 * Correção de 22/10/2026 (pedido do Rocha: "se eu busco em uma empresa, essa
 * busca continua em outras empresas"). `busca`, `filtro` (forma de pagamento)
 * e `filtroStatus` eram variáveis únicas da página: o texto digitado no Resumo
 * da MOMENTUM continuava valendo ao abrir a SLIM — a lista vinha filtrada por
 * algo que o conferente nem tinha digitado ali (e um filtro "BOLETO" numa
 * empresa sem boleto deixava a lista vazia). Agora os três ficam guardados POR
 * CONFERÊNCIA, no mesmo padrão do "Mostrar todas": empresa nova abre sem busca
 * e sem filtro; voltar à anterior traz de volta o que estava nela. Só na
 * memória da página (F5 limpa tudo).
 */
const filtrosPorConferencia = new Map();
let chaveDosFiltros = "";
function sincronizarFiltros() {
  const nova = chaveDaLista();
  if (nova === chaveDosFiltros) return;
  if (chaveDosFiltros) filtrosPorConferencia.set(chaveDosFiltros, { filtro, filtroStatus, busca });
  ({ filtro, filtroStatus, busca } = filtrosPorConferencia.get(nova) || { filtro: null, filtroStatus: null, busca: "" });
  chaveDosFiltros = nova;
  modoSelecao = false;
  limparLote();
  const campo = $("res-busca");
  if (campo) campo.value = busca;
}
let ultimoAberto = null;   // cartão de onde o conferidor foi aberto
/**
 * Pedido do Rocha em 07/10/2026: ao entrar numa empresa, o Resumo abria lá
 * embaixo, no cartão da última solicitação aberta, e com muitas solicitações
 * era preciso rolar tudo de volta até o topo. A causa: `ultimoAberto` nunca
 * era limpo, então QUALQUER redesenho do Resumo (entrar na empresa de novo,
 * trocar filtro, digitar na busca) pulava para aquele cartão. Agora o pulo é
 * de uso único: só vale na volta imediata da solicitação aberta pelo próprio
 * Resumo (para continuar de onde parou). Em todos os outros casos o Resumo
 * abre no topo (irPara já faz window.scrollTo(0, 0)).
 */
let voltarAoCartao = false;

/* --------------------------------------------------- status em lote (28/12/2026) */
/**
 * Pedido do Rocha: "como podemos fazer para selecionar vários e colocar o status
 * desejado? ... cansa marcar um a um". Duas travas de conferência:
 *  - só entra no lote o que está na lista filtrada/buscada (nada escondido muda);
 *  - nada é gravado sem a confirmação, que conta as que têm apontamento e as que
 *    já têm outro status. O texto do parecer nunca é alterado.
 */
let modoSelecao = false;     // ligado pelo botão "Seleção"; fora dele a lista é a de sempre
const selecionadas = new Set();
let listaVisivel = [];       // o que o filtro e a busca deixaram na lista
let ultimaMarcada = null;    // para o Shift+clique
let statusPedido = "";       // aguardando a confirmação
let loteFeito = null;        // o último lote aplicado, para o Desfazer

function limparLote() {
  selecionadas.clear(); ultimaMarcada = null; statusPedido = ""; loteFeito = null;
}

const marcadas = () => listaVisivel.filter((s) => selecionadas.has(s.sn));
const plural = (n) => `${n} ${n === 1 ? "solicitação" : "solicitações"}`;

/** Botão "Seleção", ao lado de "Ocultar". */
function renderBotaoSelecao() {
  let botao = $("btn-selecao");
  if (!botao) {
    const grupo = document.createElement("div");
    grupo.className = "cabecalho-botoes";
    botao = document.createElement("button");
    botao.type = "button";
    botao.id = "btn-selecao";
    botao.className = "botao fantasma";
    $("btn-lista").before(grupo);
    grupo.append(botao, $("btn-lista"));
    botao.onclick = () => {
      modoSelecao = !modoSelecao;
      limparLote();
      if (modoSelecao && $("res-lista").hidden) $("btn-lista").click();
      redesenharResumo();
    };
  }
  botao.textContent = modoSelecao ? "Concluir seleção" : "Seleção";
  botao.setAttribute("aria-pressed", String(modoSelecao));
}

/** Marca ou desmarca um cartão; com Shift, o intervalo desde o último. */
function alternarCartao(sn, intervalo) {
  const marcar = !selecionadas.has(sn);
  const de = listaVisivel.findIndex((s) => s.sn === ultimaMarcada);
  const ate = listaVisivel.findIndex((s) => s.sn === sn);
  let faixa = intervalo && de >= 0
    ? listaVisivel.slice(Math.min(de, ate), Math.max(de, ate) + 1) : [listaVisivel[ate]];
  // com a lista recolhida, o intervalo não passa do que está à vista
  if (!listaCompleta()) faixa = faixa.filter((s) => listaVisivel.indexOf(s) < LIMITE_LISTA);
  marcarSelecao(faixa, marcar);
  ultimaMarcada = sn;
  atualizarSelecao();
}

/** Redesenha o Resumo sem mandar a página de volta para o topo. */
function redesenharResumo() {
  const y = window.scrollY;
  mostrarResumo();
  window.scrollTo(0, y);
}

function marcarSelecao(lista, marcar) {
  for (const s of lista) marcar ? selecionadas.add(s.sn) : selecionadas.delete(s.sn);
  statusPedido = ""; loteFeito = null;
}

/** Atualiza caixas e barra sem redesenhar os cartões (não perde o foco nem a rolagem). */
function atualizarSelecao() {
  for (const cartao of $("res-corpo").querySelectorAll(".parecer")) {
    const on = selecionadas.has(cartao.dataset.sn);
    cartao.classList.toggle("parecer--sel", on);
    const caixa = cartao.querySelector(".parecer__sel");
    if (caixa) caixa.checked = on;
  }
  renderLote();
}

function renderLote() {
  let barra = $("res-selecao");
  if (!barra) {
    barra = document.createElement("div");
    barra.id = "res-selecao";
    barra.className = "selbar";
    $("res-corpo").before(barra);
    barra.onclick = cliqueNoLote;
  }
  const sel = marcadas();
  const semApont = listaVisivel.filter((s) => !temApontamento(s));
  if (!modoSelecao || (!listaVisivel.length && !loteFeito)) { barra.innerHTML = ""; return; }

  const aviso = loteFeito
    ? `<div class="selbar__linha selbar__feito" role="status">
         <span>${plural(loteFeito.itens.length)} marcada${loteFeito.itens.length === 1 ? "" : "s"} como <b>${loteFeito.status}</b>.</span>
         <button type="button" class="linkbtn" data-sel="desfazer">Desfazer</button>
       </div>` : "";

  const todas = sel.length > 0 && sel.length === listaVisivel.length;
  let linha = !listaVisivel.length ? "" : `<div class="selbar__linha">
      <label><input type="checkbox" data-sel="todas" ${todas ? "checked" : ""}>
        ${sel.length ? `${sel.length} selecionada${sel.length === 1 ? "" : "s"} · R$ ${moeda(sel.reduce((t, s) => t + (s.valor || 0), 0))}`
                     : `Selecionar todas (${listaVisivel.length})`}</label>
      ${!sel.length && semApont.length && semApont.length < listaVisivel.length
        ? `<button type="button" class="linkbtn" data-sel="sem-apontamento">só as sem apontamento (${semApont.length})</button>` : ""}
      <div class="selbar__acoes"><span>Marcar como:</span>${STATUS.map((st) =>
          `<button type="button" class="chip-st chip-st--${CLASSE_STATUS[st.valor]} on" data-status="${st.valor}"${
            sel.length ? "" : " disabled"}>${st.valor === ESCLARECER ? "Aguardando" : st.valor}</button>`).join("")}
        ${sel.length ? `<button type="button" class="linkbtn" data-sel="limpar">limpar</button>` : ""}</div>
    </div>`;

  if (statusPedido && sel.length) {
    const apontadas = sel.filter(temApontamento).length;
    const duplic = sel.filter((s) => (s.alertasDuplicidade || [])
      .some((a) => !alertasOcultosDe(s.sn).includes(a))).length;
    const trocadas = sel.filter((s) => estado.pareceres[s.sn]?.status &&
      estado.pareceres[s.sn].status !== statusPedido).length;
    const limpas = sel.length - apontadas;
    linha += `<div class="selbar__pergunta">
      <p>Marcar <b>${plural(sel.length)}</b> como <b>${statusPedido}</b>?</p>
      ${apontadas ? `<p class="selbar__atencao">${apontadas} ${apontadas === 1 ? "tem" : "têm"} apontamento${
          duplic ? ` (${duplic} de possível duplicidade)` : ""}.</p>` : ""}
      ${trocadas ? `<p class="selbar__atencao">${trocadas} já ${trocadas === 1 ? "tem" : "têm"} outro status, que será trocado.</p>` : ""}
      <div>
        ${apontadas && limpas
          ? `<button type="button" class="botao primario" data-sel="limpas">Só nas ${limpas} sem apontamento</button>
             <button type="button" class="botao fantasma" data-sel="aplicar">Em todas as ${sel.length}</button>`
          : `<button type="button" class="botao ${apontadas ? "fantasma" : "primario"}" data-sel="aplicar">${
               apontadas ? "Marcar mesmo com apontamento" : "Confirmar"}</button>`}
        <button type="button" class="linkbtn" data-sel="cancelar">cancelar</button>
      </div>
    </div>`;
  }
  barra.innerHTML = aviso + linha;
  const caixa = barra.querySelector('[data-sel="todas"]');
  if (caixa) caixa.indeterminate = sel.length > 0 && !todas;
}

function aplicarLote(alvos, status) {
  const itens = [];
  for (const s of alvos) {
    const atual = estado.pareceres[s.sn] || { status: "", parecer: "" };
    if (atual.status === status) continue;
    itens.push({ sn: s.sn, antes: atual.status || "" });
    estado.pareceres[s.sn] = { ...atual, status };
  }
  if (itens.length) salvar();
  limparLote();
  if (itens.length) loteFeito = { status, itens };
  redesenharResumo();
}

function desfazerLote() {
  if (!loteFeito) return;
  for (const { sn, antes } of loteFeito.itens) {
    const atual = estado.pareceres[sn];
    // se o status foi mudado depois do lote, vale a mudança mais nova
    if (atual?.status === loteFeito.status) estado.pareceres[sn] = { ...atual, status: antes };
  }
  salvar();
  loteFeito = null;
  redesenharResumo();
}

function cliqueNoLote(e) {
  const st = e.target.closest("[data-status]");
  if (st) { statusPedido = st.dataset.status; loteFeito = null; renderLote(); return; }
  const acao = e.target.closest("[data-sel]")?.dataset.sel;
  if (acao === "todas" || acao === "sem-apontamento") {
    const marcar = acao === "sem-apontamento" || e.target.checked;
    marcarSelecao(acao === "todas" ? listaVisivel : listaVisivel.filter((s) => !temApontamento(s)), marcar);
    // o que entra no lote fica à vista: nada de aprovar o que está recolhido
    if (marcar && !listaCompleta()) { definirListaCompleta(true); redesenharResumo(); }
    else atualizarSelecao();
  } else if (acao === "limpar") { limparLote(); atualizarSelecao(); }
  else if (acao === "cancelar") { statusPedido = ""; renderLote(); }
  else if (acao === "aplicar") aplicarLote(marcadas(), statusPedido);
  else if (acao === "limpas") aplicarLote(marcadas().filter((s) => !temApontamento(s)), statusPedido);
  else if (acao === "desfazer") desfazerLote();
}

function mostrarResumo() {
  sincronizarFiltros();   // busca e filtros são de cada conferência
  irPara("resumo");
  $("res-data").textContent =
    "· " + textoPeriodo(estado.dados.meta) +
    (estado.dados.meta.empresa ? " · " + estado.dados.meta.empresa : "");

  const contagem = Object.fromEntries(STATUS.map((s) => [s.valor, 0]));
  contagem[SEM_STATUS] = 0;
  for (const s of estado.itens) contagem[statusDoItem(s)]++;
  const classe = CLASSE_STATUS;
  $("res-totais").innerHTML =
    `<div><span>Solicitações</span><b>${estado.itens.length}</b></div>
     <div><span>Valor total</span><b>R$ ${moeda(estado.dados.validacao.valorExtraido)}</b></div>`;
  $("res-status").innerHTML = Object.entries(contagem).filter(([, n]) => n)
    .map(([k, n]) => `<div class="status-card status-card--${classe[k]}">
        <b>${n}</b><span>${k}</span></div>`).join("");

  $("res-pendencia").innerHTML = contagem[SEM_STATUS]
    ? `<div class="alerta">${contagem[SEM_STATUS]} solicitação(ões) ainda sem status.</div>`
    : contagem[ESCLARECER]
      ? `<div class="alerta esclarecer">Todas as solicitações conferidas, ${textoAguardando(contagem[ESCLARECER])}.</div>`
      : `<div class="alerta ok">Todas as solicitações conferidas.</div>`;

  const apontadas = estado.itens.filter(temApontamentoOriginal).length;
  $("res-filtros").innerHTML =
    [`<span class="chip ${filtro ? "" : "on"}" data-t="">Todas</span>`]
      .concat(ORDEM.filter((t) => estado.itens.some((s) => s.tipo === t))
        .map((t) => `<span class="chip ${filtro === t ? "on" : ""}" data-t="${t}">${t}</span>`))
      .concat(apontadas ? [`<span class="chip chip--apontada ${filtro === APONTADAS ? "on" : ""}"
        data-t="${APONTADAS}" title="Solicitações que o sistema marcou"
        >${apontadas} com apontamento</span>`] : [])
      .join("");
  $("res-filtros").querySelectorAll(".chip").forEach((c) => {
    c.onclick = () => { filtro = c.dataset.t || null; definirListaCompleta(false); mostrarResumo(); };
  });

  // Filtro de status: vale DENTRO da aba escolhida acima, com as contagens da
  // própria aba. Sem aba nova — quem está olhando "TED" quer ver os recusados
  // de TED, não trocar de lista.
  const naAba = estado.itens.filter((s) =>
    filtro === APONTADAS ? temApontamentoOriginal(s) : (!filtro || s.tipo === filtro));
  const porStatus = {};
  for (const s of naAba) porStatus[statusDoItem(s)] = (porStatus[statusDoItem(s)] || 0) + 1;
  if (filtroStatus && !porStatus[filtroStatus]) filtroStatus = null;   // sumiu nesta aba
  $("res-status-filtros").innerHTML = !filtroStatusAberto()
    ? `<button type="button" class="linkbtn" data-abrir="1">filtrar por status</button>`
    : [`<span class="chip-st ${filtroStatus ? "" : "on"}" data-s="">Todos os status</span>`]
        .concat([...STATUS.map((s) => s.valor), SEM_STATUS]
          .filter((n) => porStatus[n])
          .map((n) => `<span class="chip-st chip-st--${classe[n]} ${filtroStatus === n ? "on" : ""}"
            data-s="${n}">${n} <b>${porStatus[n]}</b></span>`))
        .concat([`<button type="button" class="linkbtn" data-abrir="0">ocultar</button>`])
        .join("");
  $("res-status-filtros").querySelectorAll(".chip-st").forEach((c) => {
    c.onclick = () => { filtroStatus = c.dataset.s || null; definirListaCompleta(false); mostrarResumo(); };
  });
  $("res-status-filtros").querySelectorAll("[data-abrir]").forEach((b) => {
    b.onclick = () => {
      const abrir = b.dataset.abrir === "1";
      localStorage.setItem(CHAVE_FILTRO_ST, abrir ? "aberto" : "oculto");
      if (!abrir) filtroStatus = null;   // filtro escondido e ativo esconderia linha da lista
      mostrarResumo();
    };
  });

  const esc = (t) => String(t ?? "").replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c]));
  // Busca (canto direito da barra de filtros). Começou em 24/09/2026 só na
  // observação/destinação ("supondo coloco 'Almoço'..."). Ampliada em
  // 21/10/2026 a pedido do Rocha: "se eu colocar uma solicitação deve buscar o
  // número da solicitação, ou um valor, ou nome de beneficiário". Agora cobre:
  //   - nº da solicitação (S.N)       ex.: 1461374
  //   - valor                         ex.: 40.653,24 · 40653,24 · R$ 140,50 · 140,5
  //   - favorecido (beneficiário)     ex.: interlight · joao (acha JOÃO)
  //   - CPF/CNPJ                      ex.: 12.345.678/0001-90 ou só os dígitos
  //   - destinação e observação       ex.: almoço
  // Regras: sem diferença de maiúsculas nem acentos; várias palavras têm que
  // aparecer TODAS (ex.: "interlight luminárias" acha a da INTERLIGHT cuja
  // destinação fala em luminárias); "R$" é ignorado. Palavra só de números
  // (com ou sem ponto/vírgula) também é comparada pelos dígitos com o S.N, o
  // CPF/CNPJ e o valor em centavos — assim "40653,24" acha R$ 40.653,24 mesmo
  // sem o ponto de milhar. Continua de fora: banco/agência/conta e chave PIX
  // (dado bancário, não descritivo — decisão de 30/09/2026).
  const normBusca = (t) => String(t ?? "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
  const digitos = (t) => String(t ?? "").replace(/\D/g, "");
  const palavrasBusca = normBusca(busca).replace(/r\$/g, " ").split(/\s+/).filter(Boolean);
  const termoBusca = palavrasBusca.join(" ");
  const casaBusca = (s) => {
    const texto = normBusca([s.sn, s.favorecido, s.cpfCnpj, s.destinacao, s.complemento,
      moeda(s.valor), String(s.valor ?? "").replace(".", ",")].join(" | "));
    const nums = [digitos(s.sn), digitos(s.cpfCnpj), String(Math.round(Number(s.valor || 0) * 100))];
    return palavrasBusca.every((p) => texto.includes(p) ||
      (/^[\d.,]+$/.test(p) && digitos(p) && nums.some((n) => n.includes(digitos(p)))));
  };
  const visiveis = naAba
    .filter((s) => !filtroStatus || statusDoItem(s) === filtroStatus)
    .filter((s) => !termoBusca || casaBusca(s));
  listaVisivel = visiveis;
  const naLista = new Set(visiveis.map((s) => s.sn));
  for (const sn of selecionadas) if (!naLista.has(sn)) { selecionadas.delete(sn); statusPedido = ""; }
  $("res-qtd").textContent = `· ${visiveis.length}` +
    (filtro === APONTADAS ? " com apontamento" : filtro ? " em " + filtro : "") +
    (filtroStatus ? ` · ${filtroStatus.toLowerCase()}` : "") +
    // .textContent (não innerHTML) já escapa sozinho — nada de esc() aqui,
    // senão um termo com "&" apareceria como "&amp;" literal na tela.
    (termoBusca ? ` · busca "${busca.trim()}"` : "");
  // voltando de uma solicitação que está além das 5 primeiras: abre a lista
  // inteira, senão o cartão de onde ele saiu estaria escondido
  if (voltarAoCartao && ultimoAberto &&
      visiveis.findIndex((s) => s.sn === ultimoAberto) >= LIMITE_LISTA) definirListaCompleta(true);
  $("res-corpo").innerHTML = visiveis
    .map((s, idx) => {
      const p = estado.pareceres[s.sn] || {};
      return `<div class="parecer${p.status ? "" : " parecer--pendente"}${
                   idx >= LIMITE_LISTA ? " parecer--alem" : ""}${selecionadas.has(s.sn) ? " parecer--sel" : ""}"
                   data-sn="${esc(s.sn)}" role="button" tabindex="0"
                   title="${modoSelecao ? "Marcar ou desmarcar" : "Abrir esta solicitação para conferir"}">
        <div class="parecer__topo">
          ${modoSelecao ? `<input type="checkbox" class="parecer__sel" ${selecionadas.has(s.sn) ? "checked" : ""}
                 aria-label="Selecionar a solicitação ${esc(s.sn)}">` : ""}
          <span class="parecer__sn">${s.sn}</span>
          <span class="parecer__valor">R$ ${moeda(s.valor)}</span>
          ${p.status
            ? `<span class="marca marca--${idDoStatus(p.status)}">${esc(p.status)}</span>`
            : `<span class="marca marca--nenhum">Sem conferir</span>`}
          <span class="parecer__abrir">Abrir</span>
        </div>
        <div class="parecer__fav">${esc(s.favorecido)}</div>
        <div class="parecer__dest">${esc(s.destinacao)}</div>
        ${temApontamento(s)
          ? `<div class="parecer__apontamento">${esc(apontamentosDe(s))}</div>` : ""}
        ${p.parecer ? `<div class="parecer__texto">${esc(p.parecer)}</div>` : ""}
      </div>`;
    }).join("");
  $("res-corpo").classList.toggle("res-corpo--completa", listaCompleta());
  $("res-corpo").classList.toggle("res-corpo--sel", modoSelecao);
  renderBotaoSelecao();
  renderLote();
  // botão criado aqui (uma vez) logo abaixo da lista, para não depender de
  // mudança no index.html
  let mais = $("res-mais");
  if (!mais) {
    mais = document.createElement("div");
    mais.id = "res-mais";
    mais.className = "res-mais";
    $("res-corpo").after(mais);
    mais.onclick = (e) => {
      if (!e.target.closest("button")) return;
      definirListaCompleta(!listaCompleta());
      mostrarResumo();
      // ao recolher, volta o topo da lista para a vista em vez de deixar a
      // pessoa lá embaixo olhando para o vazio
      if (!listaCompleta()) $("res-lista").scrollIntoView({ block: "start", behavior: "smooth" });
    };
  }
  const escondidas = visiveis.length - LIMITE_LISTA;
  mais.innerHTML = escondidas > 0
    ? `<button type="button" class="botao fantasma" aria-expanded="${listaCompleta()}">${
        listaCompleta()
          ? `Mostrar só as ${LIMITE_LISTA} primeiras`
          : `Mostrar todas (mais ${escondidas})`}</button>`
    : "";

  if (voltarAoCartao && ultimoAberto) {
    const alvo = $("res-corpo").querySelector(`[data-sn="${CSS.escape(ultimoAberto)}"]`);
    if (alvo && !$("res-lista").hidden) alvo.scrollIntoView({ block: "center" });
  }
  voltarAoCartao = false;

  // Pedido do Rocha em 25/09/2026: solicitações que sumiram de um relatório
  // mais novo mas já tinham parecer (ver mesclar()/estado.removidas) ficam
  // listadas aqui, num cartão à parte — de propósito FORA de res-totais/
  // res-status/validacao acima, que continuam refletindo só o relatório
  // atual. Cartão inteiro escondido quando não há nenhuma (a maioria dos
  // dias), pra não virar ruído permanente na tela.
  const removidas = estado.removidas || [];
  $("card-removidas").hidden = !removidas.length;
  $("res-removidas-qtd").textContent = removidas.length ? `· ${removidas.length}` : "";
  $("res-removidas-corpo").innerHTML = [...removidas]
    .sort((a, b) => (b.valor || 0) - (a.valor || 0))
    .map((r) => `<div class="parecer parecer--removida">
        <div class="parecer__topo">
          <span class="parecer__sn">${esc(r.sn)}</span>
          <span class="parecer__valor">R$ ${moeda(r.valor)}</span>
          <span class="marca marca--${idDoStatus(r.status)}">${esc(r.status)}</span>
        </div>
        <div class="parecer__fav">${esc(r.favorecido)}</div>
        <div class="parecer__dest">${esc(r.destinacao)}</div>
        ${r.parecer ? `<div class="parecer__texto">${esc(r.parecer)}</div>` : ""}
        <div class="parecer__removida-nota">Não consta mais no relatório importado em
          ${esc(r.removidoEm || "data não registrada")}.</div>
      </div>`).join("");
}

/** Abre no conferidor a solicitação do cartão clicado. */
function abrirSolicitacao(sn) {
  const i = estado.itens.findIndex((s) => s.sn === sn);
  if (i < 0) return;
  ultimoAberto = sn;
  voltarAoCartao = true;
  estado.i = i;
  irPara("revisao");
  render();
}

function ligarResumo() {
  // clique em qualquer ponto do cartão abre a solicitação, mas sem atrapalhar
  // quem estiver só selecionando texto para copiar
  $("res-corpo").onclick = (e) => {
    // no modo Seleção o cartão marca e desmarca; o "Abrir" continua abrindo
    if (modoSelecao && !e.target.closest(".parecer__abrir")) {
      const marcado = e.target.closest(".parecer");
      if (marcado) alternarCartao(marcado.dataset.sn, e.shiftKey);
      return;
    }
    if (String(window.getSelection())) return;
    const cartao = e.target.closest(".parecer");
    if (cartao) abrirSolicitacao(cartao.dataset.sn);
  };
  $("res-corpo").onkeydown = (e) => {
    if (e.key !== "Enter" && e.key !== " ") return;
    if (e.target.closest(".parecer__sel")) return;   // a barra de espaço marca a própria caixa
    const cartao = e.target.closest(".parecer");
    if (!cartao) return;
    e.preventDefault();
    if (modoSelecao) alternarCartao(cartao.dataset.sn, e.shiftKey);
    else abrirSolicitacao(cartao.dataset.sn);
  };
  $("btn-voltar").onclick = () => { irPara("revisao"); render(); };
  $("btn-imprimir").onclick = () => window.print();
  $("btn-planilha").onclick = gerarPlanilha;
  // Elemento fixo em HTML (nunca recriado pelo innerHTML de mostrarResumo),
  // de propósito: se ele fosse gerado dentro de #res-filtros/innerHTML, cada
  // tecla digitada destruiria e recriaria o <input>, perdendo o foco e o
  // cursor no meio da digitação. Por ficar fora desses containers, o valor e
  // o foco sobrevivem normalmente a cada re-render disparado pelo oninput.
  $("res-busca").oninput = (e) => { busca = e.target.value; definirListaCompleta(false); mostrarResumo(); };
  $("btn-lista").onclick = () => {
    const lista = $("res-lista");
    lista.hidden = !lista.hidden;
    $("btn-lista").textContent = lista.hidden ? "Mostrar" : "Ocultar";
    $("btn-lista").setAttribute("aria-expanded", String(!lista.hidden));
  };
  $("btn-removidas").onclick = () => {
    const lista = $("res-removidas-lista");
    lista.hidden = !lista.hidden;
    $("btn-removidas").textContent = lista.hidden ? "Mostrar" : "Ocultar";
    $("btn-removidas").setAttribute("aria-expanded", String(!lista.hidden));
  };
}

/* ---------------------------------------------------------------------- planilha */
const AZUL = "FF1F3864";        // cabeçalho
const AMBAR = "FF9C6500";       // apontamento automático
const CINZA_LINHA = "FFD9D9D9"; // divisórias
const COR_STATUS = {
  "Aprovado": "FF15803D",
  "Aguardando esclarecimentos": "FF1D4ED8",
  "Recusado": "FFB91C1C",
  // amarelo escuro: legível no branco e diferente do âmbar dos apontamentos (9C6500)
  "Complementar": "FFA16207",
};

/**
 * A biblioteca de planilha (~950KB) só é carregada quando alguém clica em gerar.
 * Tenta a cópia local primeiro — se ela não estiver no servidor, cai no CDN.
 */
async function carregarExcelJS() {
  if (window.ExcelJS) return;
  const origens = [
    "../conferencia/vendor/exceljs.min.js",
    "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js",
  ];
  for (const src of origens) {
    try {
      await new Promise((ok, falha) => {
        const s = document.createElement("script");
        s.src = src; s.onload = ok; s.onerror = () => falha(new Error(src));
        document.head.appendChild(s);
      });
      if (window.ExcelJS) return;
    } catch (e) { /* tenta a próxima origem */ }
  }
  throw Object.assign(avisoUsuario(`falha de comunicação ao carregar um componente do sistema. ${MSG_FALHA_COMUNICACAO.replace(/^Falha de comunicação com o servidor\. /, "")}`, true),
    { detalheTecnico: `biblioteca ExcelJS não carregou (${origens.join(" | ")})` });
}

/**
 * Biblioteca de LEITURA de planilha (SheetJS, ~880KB) — usada só quando o
 * relatório é enviado em .xlsx/.xls, mesmo padrão de carregarExcelJS()
 * acima (que é só de ESCRITA, pros botões "Gerar planilha"/"Imprimir").
 * Tenta a cópia local primeiro (já está em vendor/), cai no CDN se faltar.
 */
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
    } catch (e) { /* tenta a próxima origem */ }
  }
  throw Object.assign(avisoUsuario(`falha de comunicação ao carregar um componente do sistema. ${MSG_FALHA_COMUNICACAO.replace(/^Falha de comunicação com o servidor\. /, "")}`, true),
    { detalheTecnico: `biblioteca SheetJS não carregou (${origens.join(" | ")})` });
}

function baixar(blob, nome) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = nome; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/* ------------------------------------------------------------------ anexos */
/**
 * Anexos (PDF, .msg etc.) de cada solicitação, guardados no Supabase.
 * Usa a MESMA sessão que o login do NOCTUS grava em localStorage — este
 * módulo não tem tela de login própria; se não houver sessão válida, só
 * mostra um aviso pedindo para entrar no site principal.
 */
let anexosEstado = { chave: null, lista: [] };

function sessaoAtual() {
  const bruto = localStorage.getItem(CHAVE_SESSAO);
  if (!bruto) return null;
  try {
    const s = JSON.parse(bruto);
    if (!s.accessToken || !s.expiresAt || s.expiresAt < Date.now()) return null;
    return s;
  } catch {
    return null;
  }
}

/**
 * Renova a sessão de login usando o refreshToken salvo (mesmo grant_type que
 * o painel principal usa). Só é chamada de perto do vencimento do token e com
 * o conferente ativo — ver ligarRenovacaoDeSessao().
 */
async function renovarSessao() {
  const bruto = localStorage.getItem(CHAVE_SESSAO);
  if (!bruto) return null;
  let s;
  try {
    s = JSON.parse(bruto);
  } catch {
    return null;
  }
  if (!s.refreshToken) return null;
  let resp;
  try {
    resp = await fetch(SB_URL + "/auth/v1/token?grant_type=refresh_token", {
      method: "POST",
      headers: { apikey: SB_KEY, "Content-Type": "application/json" },
      body: JSON.stringify({ refresh_token: s.refreshToken }),
    });
  } catch {
    return null;
  }
  const dados = await resp.json().catch(() => ({}));
  if (!resp.ok || !dados.access_token) return null;
  const nova = {
    user: s.user,
    accessToken: dados.access_token,
    refreshToken: dados.refresh_token || s.refreshToken,
    expiresAt: Date.now() + (dados.expires_in || 3600) * 1000,
  };
  try { localStorage.setItem(CHAVE_SESSAO, JSON.stringify(nova)); }
  catch {   // navegador cheio: libera cópias antigas para não perder a sessão
    liberarEspaco(null, 20000);
    try { localStorage.setItem(CHAVE_SESSAO, JSON.stringify(nova)); } catch { /* segue com a sessão em memória */ }
  }
  return nova;
}

/**
 * Mantém a sessão viva enquanto o conferente está usando o módulo: renova
 * pouco antes do token vencer, mas só se houve atividade recente. Depois de
 * LIMITE_INATIVIDADE sem clique/tecla/scroll, para de renovar e deixa a
 * sessão expirar no prazo normal — não mantém a sessão viva pra sempre com a
 * aba esquecida aberta e sem uso.
 */
function ligarRenovacaoDeSessao() {
  let ultimaAtividade = Date.now();
  const marcar = () => { ultimaAtividade = Date.now(); };
  ["click", "keydown", "mousemove", "scroll", "touchstart"].forEach((ev) =>
    window.addEventListener(ev, marcar, { passive: true }));

  const LIMITE_INATIVIDADE = 60 * 60 * 1000; // 60min sem atividade: para de renovar
  const MARGEM_RENOVACAO = 5 * 60 * 1000;    // renova quando faltar menos de 5min
  const INTERVALO = 60 * 1000;               // confere a cada 1min

  setInterval(async () => {
    const s = sessaoAtual();
    if (!s) return;
    if (Date.now() - ultimaAtividade > LIMITE_INATIVIDADE) return;
    if (s.expiresAt - Date.now() > MARGEM_RENOVACAO) return;
    await renovarSessao();
  }, INTERVALO);
}

/** Usuário logado (mesma sessão do painel principal), ou null se ninguém entrou. */
function usuarioAtual() {
  return sessaoAtual()?.user || null;
}

/**
 * O administrador do NOCTUS é UMA pessoa só, o Rocha (pedido dele em
 * 05/10/2026: "só eu vou poder ter acesso a opção de configurações"). Por isso
 * o papel "admin" sozinho não basta: a sessão também precisa ser a do usuário
 * fixo "Pedro Rocha" (o mesmo cadastrado em dd, no app.js, com e-mail abaixo).
 * Quem se cadastra pelo site sempre nasce "user" (função noctus-signup) e o
 * cadastro com esse nome é recusado por já existir — então, na prática, o
 * papel só chega a quem é o Rocha; a segunda trava cobre o dia em que alguém
 * receber "admin" direto no banco por engano.
 */
const ADMIN_USUARIO = "pedro rocha";
const ADMIN_EMAIL = "pedro.rocha@momentum.com.br";

/** Administrador PRINCIPAL: papel "admin" E a identidade do Rocha. Só ele
 *  gerencia usuários (lista, perfil, exclusão). */
function ehAdminPrincipal() {
  const u = usuarioAtual();
  if (!u || !Array.isArray(u.roles) || !u.roles.includes("admin")) return false;
  return [u.username, u.displayName, u.id]
    .some((v) => String(v || "").trim().toLowerCase() === ADMIN_USUARIO);
}

/** Qualquer administrador (o principal ou quem ele promoveu, desde
 *  16/10/2026): mexe no OTN. O servidor confere de novo na hora de gravar
 *  (função noctus_eh_admin nas regras da tabela config_noctus). */
function ehAdmin() {
  const u = usuarioAtual();
  return !!u && Array.isArray(u.roles) && u.roles.includes("admin");
}

/**
 * Confere NO SERVIDOR quem é o dono do token da sessão (Supabase /auth/v1/user)
 * e só aceita o e-mail do administrador. O ehAdmin() acima lê o papel guardado
 * no navegador, que qualquer pessoa consegue editar pelo DevTools; esta é a
 * confirmação que não dá pra forjar localmente, usada antes de mostrar a lista
 * de usuários (dado de outras pessoas).
 */
async function adminConfirmadoNoServidor() {
  const token = sessaoAtual()?.accessToken;
  if (!token) return false;
  try {
    const r = await fetch(`${SB_URL}/auth/v1/user`, {
      headers: { apikey: SB_KEY, Authorization: `Bearer ${token}` },
    });
    if (!r.ok) return false;
    const j = await r.json();
    return String(j?.email || "").trim().toLowerCase() === ADMIN_EMAIL;
  } catch { return false; }
}

/**
 * Identificador do usuário atual pra separar os dados de cada um no localStorage
 * (cada conferente só vê e mexe nas próprias conferências em andamento). Sem
 * sessão, cai num escopo fixo — mesmo comportamento de antes do cadastro existir.
 */
function escopoUsuario() {
  if (escopoDaPagina) return escopoDaPagina;
  const u = usuarioAtual() || usuarioGravado();
  const base = String(u?.username || u?.id || "sem-login").trim().toLowerCase();
  const escopo = base.replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 40) || "sem-login";
  if (escopo !== "sem-login") escopoDaPagina = escopo;
  return escopo;
}
/**
 * Pedido do Rocha em 14/10/2026 ("estou conferindo e não está salvando").
 * Causa: o login do NOCTUS vale 1 hora. O escopo do usuário era recalculado
 * a CADA gravação a partir da sessão VÁLIDA; quando a hora passava no meio da
 * conferência, sessaoAtual() voltava null, o escopo virava "sem-login" e os
 * pareceres seguintes iam para outra chave (…conferencia.sem-login.…). Ao
 * entrar de novo, a lista mostrava a chave do usuário, parada no ponto em que
 * a sessão venceu — parecia que nada tinha sido salvo.
 * Correção: o escopo (1) usa o usuário gravado na sessão mesmo com o token
 * vencido — o escopo só separa o progresso de cada pessoa neste navegador,
 * não é autorização de nada — e (2) fica fixo durante a página, uma vez
 * conhecido. O que já tinha caído em "sem-login" é devolvido ao usuário por
 * migrarChaves() (ver "devolver órfãs").
 */
let escopoDaPagina = null;
function usuarioGravado() {
  try { return JSON.parse(localStorage.getItem(CHAVE_SESSAO) || "null")?.user || null; }
  catch { return null; }
}

const escAnexo = (t) =>
  String(t ?? "").replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function tamanhoLegivel(bytes) {
  if (!(bytes >= 0)) return "";
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(0) + " KB";
  return (bytes / (1024 * 1024)).toFixed(1) + " MB";
}

async function anexosFetch(caminho, opcoes = {}) {
  const sessao = sessaoAtual();
  if (!sessao) throw new Error("sem sessão");
  const headers = Object.assign(
    { apikey: SB_KEY, Authorization: "Bearer " + sessao.accessToken },
    opcoes.headers || {}
  );
  return fetch(SB_URL + caminho, Object.assign({}, opcoes, { headers }));
}

async function listarAnexos(lote, sn) {
  const q = `lote=eq.${encodeURIComponent(lote)}&sn=eq.${encodeURIComponent(sn)}`;
  const r = await anexosFetch(
    `/rest/v1/anexos_conferencia?${q}&select=id,nome,tipo,tamanho,caminho,criado_em&order=criado_em.asc`
  );
  if (!r.ok) throw new Error("não consegui listar os anexos");
  return r.json();
}

async function subirAnexo(lote, sn, arquivo) {
  const nomeSeguro = arquivo.name.replace(/[^A-Za-z0-9._-]+/g, "_");
  const caminho = `${lote}/${sn}/${Date.now()}-${nomeSeguro}`;
  const up = await anexosFetch(`/storage/v1/object/anexos-conferencia/${caminho}`, {
    method: "POST",
    headers: { "Content-Type": arquivo.type || "application/octet-stream" },
    body: arquivo,
  });
  if (!up.ok) throw new Error("não consegui enviar o arquivo");
  const ins = await anexosFetch(`/rest/v1/anexos_conferencia`, {
    method: "POST",
    headers: { "Content-Type": "application/json", Prefer: "return=representation" },
    body: JSON.stringify({
      lote, sn, nome: arquivo.name, tipo: arquivo.type, tamanho: arquivo.size, caminho,
    }),
  });
  if (!ins.ok) throw new Error("o arquivo foi enviado, mas não consegui salvar o registro dele");
  return ins.json();
}

async function removerAnexo(anexo) {
  await anexosFetch(`/storage/v1/object/anexos-conferencia/${anexo.caminho}`, { method: "DELETE" });
  const del = await anexosFetch(`/rest/v1/anexos_conferencia?id=eq.${anexo.id}`, { method: "DELETE" });
  if (!del.ok) throw new Error("não consegui remover o anexo");
}

async function baixarAnexo(anexo) {
  const r = await anexosFetch(`/storage/v1/object/anexos-conferencia/${anexo.caminho}`);
  if (!r.ok) throw new Error("não consegui baixar o anexo");
  baixar(await r.blob(), anexo.nome);
}

function anexosAviso(texto, erro) {
  const el = $("anexos-status");
  if (!el) return;
  el.textContent = texto || "";
  el.classList.toggle("erro-texto", !!erro);
}

function renderAnexosLista(lista) {
  const caixa = $("anexos-lista");
  caixa.innerHTML = lista.length
    ? lista.map((a) => `
        <div class="anexo-item" data-id="${a.id}">
          <span class="anexo-item__nome" title="${escAnexo(a.nome)}">${escAnexo(a.nome)}</span>
          <span class="anexo-item__tam sub">${tamanhoLegivel(a.tamanho)}</span>
          <button type="button" class="linkbtn anexo-item__baixar">Abrir</button>
          <button type="button" class="anexo-item__remover" title="Remover anexo">✕</button>
        </div>`).join("")
    : `<div class="sub">Nenhum arquivo anexado ainda.</div>`;

  caixa.querySelectorAll(".anexo-item__baixar").forEach((btn) => {
    btn.onclick = () => {
      const id = btn.closest(".anexo-item").dataset.id;
      const a = lista.find((x) => String(x.id) === id);
      if (!a) return;
      btn.disabled = true;
      baixarAnexo(a)
        .catch((e) => anexosAviso(msgErro(e, "Não consegui abrir o anexo"), true))
        .finally(() => { btn.disabled = false; });
    };
  });
  caixa.querySelectorAll(".anexo-item__remover").forEach((btn) => {
    btn.onclick = () => {
      const id = btn.closest(".anexo-item").dataset.id;
      const a = lista.find((x) => String(x.id) === id);
      if (!a) return;
      btn.disabled = true;
      removerAnexo(a)
        .then(() => carregarAnexos())
        .catch((e) => { anexosAviso(msgErro(e, "Não consegui remover o anexo"), true); btn.disabled = false; });
    };
  });
}

/** Recarrega a lista de anexos da solicitação atualmente aberta na revisão. */
async function carregarAnexos() {
  const s = estado.itens[estado.i];
  if (!s) return;
  const sessao = sessaoAtual();
  const semLogin = $("anexos-sem-login"), area = $("anexos-area");
  if (semLogin) semLogin.classList.toggle("oculto", !!sessao);
  if (area) area.classList.toggle("oculto", !sessao);
  if (!sessao) return;

  const lote = chaveLoteBase(estado.dados);
  const minhaChave = `${lote}::${s.sn}`;
  anexosEstado.chave = minhaChave;
  $("anexos-lista").innerHTML = `<div class="sub">Carregando anexos…</div>`;
  anexosAviso("", false);
  try {
    const lista = await listarAnexos(lote, s.sn);
    if (anexosEstado.chave !== minhaChave) return; // já navegou para outra solicitação
    anexosEstado.lista = lista;
    renderAnexosLista(lista);
  } catch (e) {
    if (anexosEstado.chave !== minhaChave) return;
    $("anexos-lista").innerHTML = `<div class="sub">${escAnexo(msgErro(e, "Não consegui carregar os anexos"))}</div>`;
  }
}

function ligarAnexos() {
  $("anexos-btn").onclick = () => $("anexos-input").click();
  $("anexos-input").onchange = async () => {
    const arquivo = $("anexos-input").files[0];
    $("anexos-input").value = "";
    if (!arquivo) return;
    const s = estado.itens[estado.i];
    const lote = chaveLoteBase(estado.dados);
    const minhaChave = `${lote}::${s.sn}`;
    $("anexos-btn").disabled = true;
    anexosAviso(`Enviando "${arquivo.name}"…`, false);
    try {
      await subirAnexo(lote, s.sn, arquivo);
      if (anexosEstado.chave === minhaChave) { anexosAviso("", false); await carregarAnexos(); }
    } catch (e) {
      anexosAviso(msgErro(e, "Não consegui anexar o arquivo"), true);
    } finally {
      $("anexos-btn").disabled = false;
    }
  };
}

/** Mostra um erro no lugar do bloco de pendência, sem alert() nativo. */
function alertaNoResumo(texto) {
  $("res-pendencia").innerHTML = `<div class="alerta erro">${texto}</div>`;
}

const statusDe = (sn) => estado.pareceres[sn]?.status || "";
const statusNaPlanilha = (sn) => statusDe(sn) || "Sem conferir";
const parecerDe = (sn) => estado.pareceres[sn]?.parecer || "";

/**
 * Dados bancários do FAVORECIDO para a planilha (02/12/2026, pedido do Rocha:
 * "traga uma coluna ... com os dados bancários"). Mesma origem do painel
 * "Dados Bancários" da revisão (banco/agência/conta nas solicitações TED e
 * TRANSFERÊNCIA; a chave, quando PIX). DÉBITO EM CONTA e BOLETO não trazem
 * esse dado no relatório do SCK, então a célula fica vazia. Diferente do
 * painel, aqui sai o que existir mesmo incompleto: sumir com a agência que
 * faltou esconderia justamente o que o conferente precisa ver.
 */
function dadosBancariosTexto(s) {
  const t = (v) => String(v ?? "").trim();
  const partes = [
    t(s.banco) && `Banco ${t(s.banco)}`,
    t(s.agencia) && `Agência ${t(s.agencia)}`,
    t(s.contaBancaria) && `Conta ${t(s.contaBancaria)}`,
  ].filter(Boolean);
  if (partes.length) return partes.join(" · ");
  // relatório em Excel: a chave PIX só vem em `complemento` (o leitor do Excel não preenche `chavePix`)
  const chave = t(s.chavePix) || (s.tipo === "PIX" ? t(s.complemento) : "");
  return chave ? `Chave PIX: ${chave}` : "";
}

/** Largura de coluna pelo maior conteúdo, com piso e teto. */
function largura(valores, minimo, maximo) {
  const maior = valores.reduce((m, v) => Math.max(m, String(v ?? "").length), 0);
  return Math.min(Math.max(minimo, maior + 2), maximo);
}

function estilizarCabecalho(linha) {
  linha.height = 24;
  linha.eachCell((c) => {
    c.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
    c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
    c.alignment = { vertical: "middle", horizontal: "left" };
    c.border = { bottom: { style: "thin", color: { argb: AZUL } } };
  });
}

/** Aba de solicitações. `comTipo` inclui a coluna Tipo (usada só na aba TODAS). */
function abaSolicitacoes(wb, nome, itens, comTipo) {
  const ws = wb.addWorksheet(nome, {
    views: [{ showGridLines: false, state: "frozen", ySplit: 1 }],
  });
  const colunas = [
    { header: "S.N", key: "sn" },
    ...(comTipo ? [{ header: "Tipo", key: "tipo" }] : []),
    { header: "Solicitante", key: "solicitante" },
    { header: "Competente", key: "competente" },
    { header: "Favorecido", key: "favorecido" },
    { header: "Destinação", key: "destinacao" },
    { header: "Dados bancários", key: "dadosBancarios" },
    { header: "Valor (R$)", key: "valor" },
    { header: "Status", key: "status" },
    { header: "Parecer", key: "parecer" },
    { header: "Apontamentos", key: "apontamentos" },
  ];
  ws.columns = colunas;

  for (const s of itens) {
    ws.addRow({
      sn: s.sn, tipo: s.tipo, solicitante: s.solicitante, competente: s.competente,
      valor: s.valor, favorecido: s.favorecido, destinacao: s.destinacao,
      dadosBancarios: dadosBancariosTexto(s),
      apontamentos: apontamentosParaExcel(s),
      status: statusNaPlanilha(s.sn), parecer: parecerDe(s.sn),
    });
  }

  // largura pelo conteúdo; as colunas longas quebram linha e o Excel ajusta a altura
  const w = (k, min, max) => largura(itens.map((s) => ({
    sn: s.sn, tipo: s.tipo, solicitante: s.solicitante, competente: s.competente,
    valor: moeda(s.valor), favorecido: s.favorecido,
    destinacao: s.destinacao, dadosBancarios: dadosBancariosTexto(s),
    apontamentos: apontamentosParaExcel(s),
    status: statusNaPlanilha(s.sn), parecer: parecerDe(s.sn),
  }[k])).concat(colunas.find((c) => c.key === k).header), min, max);

  ws.getColumn("sn").width = w("sn", 10, 14);
  if (comTipo) ws.getColumn("tipo").width = w("tipo", 14, 22);
  ws.getColumn("solicitante").width = w("solicitante", 16, 28);
  ws.getColumn("competente").width = w("competente", 16, 28);
  ws.getColumn("favorecido").width = w("favorecido", 22, 42);
  ws.getColumn("destinacao").width = 58;
  ws.getColumn("dadosBancarios").width = w("dadosBancarios", 22, 46);
  ws.getColumn("valor").width = 14;
  ws.getColumn("apontamentos").width = 38;
  ws.getColumn("status").width = 27;
  ws.getColumn("parecer").width = 46;

  estilizarCabecalho(ws.getRow(1));

  ws.eachRow((linha, n) => {
    if (n === 1) return;
    linha.eachCell((c) => {
      c.font = { name: "Calibri", size: 11 };
      c.alignment = { vertical: "top", wrapText: false };
      c.border = { bottom: { style: "hair", color: { argb: CINZA_LINHA } } };
    });
    linha.getCell("valor").numFmt = "#,##0.00";
    linha.getCell("valor").alignment = { vertical: "top", horizontal: "right" };
    for (const k of ["solicitante", "competente", "favorecido", "destinacao", "dadosBancarios", "apontamentos", "parecer"]) {
      linha.getCell(k).alignment = { vertical: "top", wrapText: true };
    }
    // o apontamento é do sistema, não do conferente: fica marcado, não escondido
    const ap = linha.getCell("apontamentos");
    if (ap.value) ap.font = { name: "Calibri", size: 11, bold: true, color: { argb: AMBAR } };
    const st = linha.getCell("status");
    st.font = { name: "Calibri", size: 11, bold: !!COR_STATUS[st.value],
                color: { argb: COR_STATUS[st.value] || "FF808080" } };
  });

  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: colunas.length } };
  return ws;
}

function abaResumo(wb) {
  const ws = wb.addWorksheet("RESUMO", { views: [{ showGridLines: false }] });
  ws.columns = [{ width: 30 }, { width: 10 }, { width: 18 }, { width: 12 },
                { width: 28 }, { width: 12 }, { width: 14 }];

  const titulo = (linha, texto, tamanho) => {
    const c = ws.getCell(`A${linha}`);
    c.value = texto;
    c.font = { name: "Calibri", size: tamanho, bold: true, color: { argb: AZUL } };
  };
  const cabecalho = (linha, textos) => {
    const l = ws.getRow(linha);
    textos.forEach((t, i) => (l.getCell(i + 1).value = t));
    l.height = 22;
    for (let i = 1; i <= textos.length; i++) {
      const c = l.getCell(i);
      c.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
      c.alignment = { vertical: "middle", horizontal: i === 1 ? "left" : "center", wrapText: true };
    }
  };

  titulo(1, "CONFERÊNCIA DE PAGAMENTOS", 16);
  ws.getCell("A2").value =
    `Relatório de ${textoPeriodo(estado.dados.meta) || "—"} · ${estado.itens.length} solicitações · ` +
    `R$ ${moeda(estado.dados.validacao.valorExtraido)}`;
  ws.getCell("A2").font = { name: "Calibri", size: 11, color: { argb: "FF595959" } };
  ws.getCell("A3").value = estado.dados.meta.empresa || "";
  ws.getCell("A3").font = { name: "Calibri", size: 10, color: { argb: "FF808080" } };

  // quantas solicitações o próprio sistema marcou — evidência de que a
  // verificação automática rodou, e quanto ela achou
  const comApontamento = estado.itens.filter((s) => apontamentosParaExcel(s)).length;
  ws.getCell("A4").value = comApontamento
    ? `${comApontamento} solicitação(ões) com apontamento automático — ver coluna "Apontamentos"`
    : "Nenhum apontamento automático neste lote";
  ws.getCell("A4").font = comApontamento
    ? { name: "Calibri", size: 11, bold: true, color: { argb: AMBAR } }
    : { name: "Calibri", size: 10, color: { argb: "FF808080" } };

  // ---- por forma de pagamento
  titulo(5, "POR FORMA DE PAGAMENTO", 12);
  const nomes = STATUS.map((s) => s.valor);
  cabecalho(6, ["Forma de pagamento", "Qtde", "Valor (R$)", ...nomes, "Sem conferir"]);

  let linha = 7;
  const tipos = ORDEM.filter((t) => estado.itens.some((s) => s.tipo === t));
  for (const t of tipos) {
    const doTipo = estado.itens.filter((s) => s.tipo === t);
    const conta = (v) => doTipo.filter((s) => (statusDe(s.sn) || "Sem conferir") === v).length;
    const l = ws.getRow(linha);
    l.getCell(1).value = t;
    l.getCell(2).value = doTipo.length;
    l.getCell(3).value = doTipo.reduce((a, s) => a + (s.valor || 0), 0);
    nomes.forEach((n, i) => (l.getCell(4 + i).value = conta(n)));
    l.getCell(4 + nomes.length).value = conta("Sem conferir");
    linha++;
  }

  const total = ws.getRow(linha);
  total.getCell(1).value = "TOTAL";
  total.getCell(2).value = { formula: `SUM(B7:B${linha - 1})` };
  total.getCell(3).value = { formula: `SUM(C7:C${linha - 1})` };
  for (let i = 0; i <= nomes.length; i++) {
    const col = String.fromCharCode(68 + i); // D em diante
    total.getCell(4 + i).value = { formula: `SUM(${col}7:${col}${linha - 1})` };
  }
  const fimTipos = linha;

  // ---- por status
  const inicioStatus = linha + 3;
  titulo(inicioStatus - 1, "POR STATUS", 12);
  cabecalho(inicioStatus, ["Status", "Qtde", "Valor (R$)", "% do valor"]);
  linha = inicioStatus + 1;
  const valorTotal = estado.itens.reduce((a, s) => a + (s.valor || 0), 0) || 1;
  for (const nome of [...nomes, "Sem conferir"]) {
    const doStatus = estado.itens.filter((s) => (statusDe(s.sn) || "Sem conferir") === nome);
    if (!doStatus.length) continue;
    const soma = doStatus.reduce((a, s) => a + (s.valor || 0), 0);
    const l = ws.getRow(linha);
    l.getCell(1).value = nome;
    l.getCell(2).value = doStatus.length;
    l.getCell(3).value = soma;
    l.getCell(4).value = soma / valorTotal;
    if (COR_STATUS[nome]) {
      l.getCell(1).font = { name: "Calibri", size: 11, bold: true, color: { argb: COR_STATUS[nome] } };
    }
    linha++;
  }

  // formatação das duas tabelas
  for (let n = 7; n < linha; n++) {
    const l = ws.getRow(n);
    l.eachCell((c, i) => {
      if (!c.font) c.font = { name: "Calibri", size: 11 };
      c.border = { bottom: { style: "hair", color: { argb: CINZA_LINHA } } };
      if (i >= 2) c.alignment = { horizontal: "center" };
      if (i === 3) { c.numFmt = "#,##0.00"; c.alignment = { horizontal: "right" }; }
    });
    if (n >= inicioStatus + 1) l.getCell(4).numFmt = "0.0%";
  }
  const lt = ws.getRow(fimTipos);
  lt.eachCell((c) => {
    c.font = { name: "Calibri", size: 11, bold: true };
    c.border = { top: { style: "thin", color: { argb: AZUL } } };
  });
  lt.getCell(3).numFmt = "#,##0.00";

  return ws;
}

async function gerarPlanilha() {
  const btn = $("btn-planilha");
  const rotulo = btn.textContent;
  btn.disabled = true; btn.textContent = "Gerando…";
  try {
    await carregarExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = "NOCTUS — Conferência de Pagamentos";
    wb.created = new Date();

    abaResumo(wb);
    abaSolicitacoes(wb, "TODAS", estado.itens, true);
    for (const tipo of ORDEM) {
      const linhas = estado.itens.filter((s) => s.tipo === tipo);
      if (linhas.length) abaSolicitacoes(wb, tipo.slice(0, 31), linhas, false);
    }

    const buffer = await wb.xlsx.writeBuffer();
    const ref = textoPeriodo(estado.dados.meta).replace(/\//g, "-").replace(/ /g, "_");
    baixar(new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }), `Conferencia_Pagamentos_${ref}.xlsx`);
  } catch (e) {
    alertaNoResumo(msgErro(e, "Não consegui gerar a planilha", MSG_FALHA_GERAL));
  } finally {
    btn.disabled = false; btn.textContent = rotulo;
  }
}

/* ------------------------------------------------- planilha de todas as conferências */

/**
 * Lê do navegador todas as conferências guardadas, já achatadas em linhas.
 *
 * A planilha do dia responde "o que eu conferi neste relatório". Esta responde
 * "o que passou por mim no período" — é ela que permite cruzar fornecedor,
 * valor e nota entre dias diferentes, coisa que a conferência de um lote só,
 * por definição, não enxerga.
 */
async function consolidarLotes(somenteData) {
  // 20/10/2026: parte das conferências pode estar só no servidor (o navegador
  // guarda as mais recentes). A planilha é registro da conferência, então
  // precisa de TODAS: o que não está aqui é baixado agora, só em memória.
  // Sem conexão para alguma delas, para com erro em vez de sair incompleta.
  const alvo = lotesSalvos().filter((l) => !somenteData || l.data === somenteData);
  const faltam = alvo.filter((l) => !lerJSON(l.chave));
  const doServidor = new Map();
  if (faltam.length) {
    const linhasSrv = faltam.length > 8
      ? await baixarTodos()
      : await Promise.all(faltam.map((l) => baixarUm(baseDaChave(l.chave))));
    for (const r of linhasSrv) if (r && !r.excluido && r.dados) doServidor.set(chaveDaBase(r.chave), r.dados);
    const semResposta = faltam.filter((l) => !doServidor.has(l.chave));
    if (semResposta.length)
      throw avisoUsuario(`${semResposta.length} conferência(s) não puderam ser baixadas do servidor. ${MSG_FALHA_COMUNICACAO}`, true);
  }
  const lotes = [];
  for (const { chave } of alvo) {
    try {
      const v = lerJSON(chave) || doServidor.get(chave);
      if (!v || !Array.isArray(v.solicitacoes)) continue;
      lotes.push({
        data: v.meta?.dataInicio || "sem data",
        empresa: nomeEmpresa(v.meta),
        solicitacoes: v.solicitacoes,
        pareceres: v.pareceres || {},
      });
    } catch (e) { /* entrada corrompida: fica de fora */ }
  }
  const ord = (d) => (d || "").split("/").reverse().join("-");
  lotes.sort((a, b) => ord(a.data).localeCompare(ord(b.data)) ||
                       a.empresa.localeCompare(b.empresa));

  const linhas = [];
  for (const l of lotes) {
    for (const s of ordenar(l.solicitacoes)) {
      const p = l.pareceres[s.sn] || {};
      // Lote de PDF: uma empresa só, l.empresa já resolve. Lote de Excel
      // (pode ter várias empresas juntas — ver parseRelatorioExcel): cada
      // solicitação carrega a SUA PRÓPRIA empresa (s.empresa), identificada
      // pela conta bancária do bloco onde ela apareceu no relatório — usa
      // essa quando existir, cai para l.empresa (PDF, ou Excel de 1 empresa
      // só) quando não.
      const empresaLinha = s.empresa || l.empresa;
      // achado em 23/09/2026 (bug do "Imprimir" do dia, ver abaResumoGeral):
      // desde que o Excel multiempresa virou uma conferência por empresa
      // (dividirPorEmpresa, em cima), l.empresa é o rótulo "código - NOME
      // OFICIAL" (rotuloEmpresa) mas s.empresa aqui embaixo é o nome curto
      // interno ("Praia Verde", não "13 - PRAIA VERDE...") — os dois
      // deixaram de ser a mesma string. plano.porEmpresa (montado a partir
      // de linhas[].empresa, ou seja, do nome CURTO) precisa dessa mesma
      // chave curta pra achar a aba do lote, não do rótulo bonito — por
      // isso guarda a chave aqui, separada do rótulo que continua em
      // l.empresa pra exibição.
      if (l.chaveEmpresa === undefined) l.chaveEmpresa = empresaLinha;
      linhas.push({
        data: l.data, empresa: empresaLinha, sn: s.sn, tipo: s.tipo,
        solicitante: s.solicitante, competente: s.competente, valor: s.valor,
        favorecido: s.favorecido, destinacao: s.destinacao,
        dadosBancarios: dadosBancariosTexto(s),
        apontamentos: apontamentosParaExcel(s),
        status: p.status || "Sem conferir", parecer: p.parecer || "",
      });
    }
  }
  return { lotes, linhas };
}

/* ------------------------------------------------- abas por empresa ("Imprimir" do dia)
 * PARÂMETROS dos nomes das abas. A ORDEM desta lista é a ordem das abas na planilha.
 * `chave` = palavra inteira (sem acento, maiúscula) procurada no nome da empresa do
 * relatório. Empresa que não casar com nenhuma chave ganha a aba "EMP <código>".
 * Só o botão "Imprimir" do dia usa isto; o consolidado geral segue como era. */
const ABAS_EMPRESA = [
  { nome: "Momentum",    chave: "MOMENTUM",    aba: "MM" },
  { nome: "RVM",         chave: "RVM",         aba: "RVM" },
  { nome: "Pick Money",  chave: "PICK MONEY",  aba: "PKM" },
  { nome: "Slim",        chave: "SLIM",        aba: "SLIM" },
  { nome: "Posto",       chave: "POSTO",       aba: "Posto" },
  { nome: "Kasil",       chave: "KASIL",       aba: "Kasil" },
  { nome: "Instituto",   chave: "INSTITUTO",   aba: "IRM" },
  { nome: "Realiza",     chave: "REALIZA",     aba: "REALIZA" },
  { nome: "Abrasma",     chave: "ABRASMA",     aba: "ABRASMA" },
  { nome: "MMH",         chave: "MMH",         aba: "MMH" },
  { nome: "M5",          chave: "M5",          aba: "M5" },
  { nome: "M3",          chave: "M3",          aba: "M3" },
  { nome: "Praia Verde", chave: "PRAIA VERDE", aba: "PV" },
];

const semAcento = (t) => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toUpperCase();
const letraColuna = (n) => { let s = ""; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
// Link interno = fórmula HYPERLINK (salto padrão do Excel). Aspas simples: "M3" parece célula.
// String(...) nos dois: acontece de menos vir undefined aqui (achado em
// 23/09/2026 — ver a nota em consolidarLotes) e sem isso o HYPERLINK
// quebra a planilha inteira em vez de só ficar com uma célula estranha.
const linkAba = (aba, rotulo = aba) => ({
  formula: `HYPERLINK("#'${String(aba).replace(/'/g, "''")}'!A1","${String(rotulo).replace(/"/g, '""')}")`,
  result: String(rotulo),
});

function nomeAbaEmpresa(empresa) {
  const txt = semAcento(empresa);
  const achou = ABAS_EMPRESA.find((e) => new RegExp(`(^|[^A-Z0-9])${e.chave}([^A-Z0-9]|$)`).test(txt));
  if (achou) return achou.aba;
  const cod = (String(empresa).match(/^\s*(\d+)/) || [])[1];
  return cod ? `EMP ${cod}` : String(empresa).replace(/[\\/?*[\]:]/g, " ").slice(0, 31);
}

/** Decide a aba de cada empresa e a ordem das abas (ordem de ABAS_EMPRESA; sem parâmetro, no fim). */
function planoAbasEmpresa(linhas) {
  const porEmpresa = new Map();                       // nome completo da empresa -> nome da aba
  for (const emp of new Set(linhas.map((l) => l.empresa))) porEmpresa.set(emp, nomeAbaEmpresa(emp));
  const pos = (a) => { const i = ABAS_EMPRESA.findIndex((e) => e.aba === a); return i < 0 ? 999 : i; };
  const abas = [...new Set(porEmpresa.values())].sort((a, b) => pos(a) - pos(b));
  return { porEmpresa, abas };
}

/** Linha 1 das abas de dados: "← RESUMO | TODAS | MM | PKM | …" (aba atual em destaque, sem link). */
function barraNavegacao(ws, plano, atual, colunas) {
  const itens = [["← RESUMO", "RESUMO GERAL"], ["TODAS", "TODAS"], ...plano.abas.map((a) => [a, a])];
  const linha = ws.getRow(1);
  linha.height = 20;
  for (let i = 1; i <= Math.max(colunas, itens.length); i++) {
    linha.getCell(i).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF2F2F2" } };
  }
  itens.forEach(([rotulo, alvo], i) => {
    const c = linha.getCell(i + 1);
    c.alignment = { vertical: "middle", horizontal: "left" };
    if (alvo === atual) {
      c.value = rotulo;
      c.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
    } else {
      c.value = linkAba(alvo, rotulo);
      c.font = { name: "Calibri", size: 10, bold: true, underline: true, color: { argb: "FF1D4ED8" } };
    }
  });
}

const COLUNAS_GERAL = [
  { header: "Data", key: "data", width: 12 },
  { header: "Empresa", key: "empresa", width: 34 },
  { header: "S.N", key: "sn", width: 12 },
  { header: "Forma de pagamento", key: "tipo", width: 20 },
  { header: "Solicitante", key: "solicitante", width: 22 },
  { header: "Competente", key: "competente", width: 22 },
  { header: "Favorecido", key: "favorecido", width: 38 },
  { header: "Destinação", key: "destinacao", width: 54 },
  { header: "Valor (R$)", key: "valor", width: 14 },
  { header: "Status", key: "status", width: 24 },
  { header: "Parecer", key: "parecer", width: 44 },
  { header: "Apontamentos", key: "apontamentos", width: 38 },
];

/** Aba de dados. Com `plano` (Imprimir do dia): barra de links na linha 1, cabeçalho na 2,
 *  filtro cobrindo todas as linhas e área de impressão sem a barra. */
function abaGeral(wb, nome, linhas, plano = null) {
  // 02/12/2026 (pedido do Rocha): o "Imprimir" do dia ganha a coluna "Dados
  // bancários". Vai por ÚLTIMO de propósito: as fórmulas do RESUMO GERAL
  // apontam colunas por letra (C, I, J, L); inserir no meio as deslocaria. O
  // consolidado geral (sem `plano`) segue com as colunas de sempre.
  const COLUNAS = plano
    ? [...COLUNAS_GERAL, { header: "Dados bancários", key: "dadosBancarios", width: 44 }]
    : COLUNAS_GERAL;
  const topo = plano ? 2 : 1;
  const ws = wb.addWorksheet(nome, {
    views: [{ showGridLines: false, state: "frozen", ySplit: topo }],
  });
  if (plano) {
    ws.columns = COLUNAS.map(({ key, width }) => ({ key, width }));
    barraNavegacao(ws, plano, nome, COLUNAS.length);
    ws.addRow(Object.fromEntries(COLUNAS.map(({ key, header }) => [key, header])));
  } else {
    ws.columns = COLUNAS.map(({ header, key, width }) => ({ header, key, width }));
  }
  for (const l of linhas) ws.addRow(l);
  estilizarCabecalho(ws.getRow(topo));

  ws.eachRow((linha, n) => {
    if (n <= topo) return;
    linha.eachCell((c) => {
      c.font = { name: "Calibri", size: 11 };
      c.alignment = { vertical: "top", wrapText: false };
      c.border = { bottom: { style: "hair", color: { argb: CINZA_LINHA } } };
    });
    linha.getCell("valor").numFmt = "#,##0.00";
    linha.getCell("valor").alignment = { vertical: "top", horizontal: "right" };
    for (const k of ["empresa", "solicitante", "competente", "favorecido", "destinacao", "dadosBancarios", "apontamentos", "parecer"]) {
      linha.getCell(k).alignment = { vertical: "top", wrapText: true };
    }
    const ap = linha.getCell("apontamentos");
    if (ap.value) ap.font = { name: "Calibri", size: 11, bold: true, color: { argb: AMBAR } };
    const st = linha.getCell("status");
    st.font = { name: "Calibri", size: 11, bold: !!COR_STATUS[st.value],
                color: { argb: COR_STATUS[st.value] || "FF808080" } };
  });

  const ultima = plano ? topo + linhas.length : topo;
  ws.autoFilter = { from: { row: topo, column: 1 }, to: { row: ultima, column: COLUNAS.length } };
  if (plano) ws.pageSetup.printArea = `A${topo}:${letraColuna(COLUNAS.length)}${ultima}`;
  return ws;
}

/** Resumo. Com `plano` (Imprimir do dia): ganha a coluna "Aba" (link p/ a aba da empresa) à
 *  esquerda de Empresa, e uma linha oculta com o atalho da aba PARAMETROS. */
function abaResumoGeral(wb, lotes, linhas, plano = null) {
  const o = plano ? 1 : 0;                       // deslocamento das colunas p/ a direita
  const ws = wb.addWorksheet("RESUMO GERAL", { views: [{ showGridLines: false }] });
  ws.columns = (o ? [12, 10, 40, 10, 16, 12, 14, 16] : [12, 40, 10, 16, 12, 14, 16])
    .map((width) => ({ width }));

  const titulo = (l, texto, tamanho) => {
    const c = ws.getCell(`A${l}`);
    c.value = texto;
    c.font = { name: "Calibri", size: tamanho, bold: true, color: { argb: AZUL } };
  };
  const cabecalho = (l, textos) => {
    const linha = ws.getRow(l);
    textos.forEach((t, i) => (linha.getCell(i + 1).value = t));
    linha.height = 22;
    for (let i = 1; i <= textos.length; i++) {
      const c = linha.getCell(i);
      c.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
      c.alignment = { vertical: "middle", horizontal: i <= 2 + o ? "left" : "center", wrapText: true };
    }
  };
  const fonteLink = { name: "Calibri", size: 11, bold: true, underline: true, color: { argb: "FF1D4ED8" } };

  const datas = [...new Set(lotes.map((l) => l.data))];
  const valorTotal = linhas.reduce((a, l) => a + (l.valor || 0), 0);
  const apontadas = linhas.filter((l) => l.apontamentos).length;
  const semConferir = linhas.filter((l) => l.status === "Sem conferir").length;

  titulo(1, "CONFERÊNCIA DE PAGAMENTOS — CONSOLIDADO", 16);
  ws.getCell("A2").value =
    `${lotes.length} conferência(s) · ${datas.length} dia(s) · ${linhas.length} solicitações · ` +
    `R$ ${moeda(valorTotal)}`;
  ws.getCell("A2").font = { name: "Calibri", size: 11, color: { argb: "FF595959" } };
  const periodo = datas.length > 1 ? `${datas[0]} a ${datas[datas.length - 1]}` : datas[0];
  ws.getCell("A3").value = datas.length
    ? `Período: ${periodo} · gerado em ${new Date().toLocaleString("pt-BR")}`
    : "";
  ws.getCell("A3").font = { name: "Calibri", size: 10, color: { argb: "FF808080" } };
  const ondeApontamentos = plano ? "ver coluna Apontamentos" : "ver aba APONTAMENTOS";
  ws.getCell("A4").value = apontadas
    ? `${apontadas} solicitação(ões) com apontamento automático — ${ondeApontamentos}`
    : "Nenhum apontamento automático no período";
  ws.getCell("A4").font = apontadas
    ? { name: "Calibri", size: 11, bold: true, color: { argb: AMBAR } }
    : { name: "Calibri", size: 10, color: { argb: "FF808080" } };
  ws.getCell("A5").value = semConferir
    ? `Atenção: ${semConferir} solicitação(ões) ainda sem parecer neste consolidado`
    : "Todas as solicitações do período estão conferidas";
  ws.getCell("A5").font = semConferir
    ? { name: "Calibri", size: 11, bold: true, color: { argb: "FFB91C1C" } }
    : { name: "Calibri", size: 10, color: { argb: "FF15803D" } };

  titulo(7, "POR DIA E EMPRESA", 12);
  cabecalho(8, o
    ? ["Data", "Aba", "Empresa", "Qtde", "Valor (R$)", "Conferidas", "Sem conferir", "Apontamentos"]
    : ["Data", "Empresa", "Qtde", "Valor (R$)", "Conferidas", "Sem conferir", "Apontamentos"]);
  // Colunas C..A(mapeando COLUNAS_GERAL): C = S.N, I = Valor, J = Status,
  // L = Apontamentos — usadas nas fórmulas abaixo. 100000 é só um limite
  // generoso de linhas (nenhuma aba real chega perto disso), pra não
  // precisar saber o tamanho exato da aba na hora de montar a fórmula
  // (as abas de dados só são escritas DEPOIS desta, ver imprimirDia/
  // gerarPlanilhaGeral — mas isso não afeta a fórmula, o Excel só resolve
  // a referência quando o arquivo é aberto).
  const escaparFormula = (t) => String(t).replace(/"/g, '""');
  // Primeira linha de dado na aba "TODAS" — ela sempre existe (ver
  // gerarPlanilhaGeral/imprimirDia, que escrevem "TODAS" nos dois casos),
  // então é usada tanto no fallback de empresa sem aba própria abaixo
  // quanto no quadro "POR STATUS NO PERÍODO", que nunca tem aba por
  // empresa e por isso sempre busca em "TODAS".
  const deTodas = (plano ? 2 : 1) + 1;
  let l = 9;
  for (const lote of lotes) {
    const chave = lote.chaveEmpresa ?? lote.empresa;
    const linha = ws.getRow(l);
    linha.getCell(1).value = lote.data;
    let aba = null;
    if (o) {
      aba = plano.porEmpresa.get(chave);
      if (aba) {
        linha.getCell(2).value = linkAba(aba);
        linha.getCell(2).font = fonteLink;
      } else {
        // não deveria acontecer (toda linha de "linhas" tem uma aba em
        // plano.porEmpresa — ver planoAbasEmpresa), mas se acontecer é
        // melhor a planilha sair sem o link do que não sair nenhuma.
        linha.getCell(2).value = "—";
      }
    }
    linha.getCell(2 + o).value = lote.empresa;

    // Qtde/Valor/Conferidas/Sem conferir/Apontamentos por FÓRMULA, buscando
    // na aba de onde os dados realmente vêm — pedido do Rocha em 23/09/2026,
    // depois do "Imprimir" do dia sair com esses números todos zerados. A
    // causa foi lote.empresa não bater mais com o texto de linha.empresa
    // (ver a nota em consolidarLotes, lá em cima) — e como o valor era só um
    // número já calculado aqui, o zero ficava indistinguível de "essa
    // empresa realmente não teve solicitação nenhuma nesse dia", sem jeito
    // de notar o problema sem abrir a aba e contar na mão. Com fórmula, o
    // número sempre reflete o que está de fato na aba de origem — e se essa
    // mesma inconsistência acontecer de novo, dá pra clicar na célula,
    // ver a fórmula e a aba que ela aponta, em vez de confiar cegamente
    // num valor que o site já entregou pronto.
    if (aba) {
      // Imprimir do dia: cada empresa tem sua própria aba (ver abaGeral) —
      // a fórmula busca direto nela, sem precisar filtrar por empresa (a
      // aba inteira já é só daquela empresa).
      const R = `'${aba}'!`;
      linha.getCell(3 + o).value = { formula: `COUNTA(${R}C3:C100000)` };
      linha.getCell(4 + o).value = { formula: `SUM(${R}I3:I100000)` };
      linha.getCell(5 + o).value = { formula: `COUNTIFS(${R}C3:C100000,"<>",${R}J3:J100000,"<>Sem conferir")` };
      linha.getCell(6 + o).value = { formula: `COUNTIFS(${R}C3:C100000,"<>",${R}J3:J100000,"Sem conferir")` };
      linha.getCell(7 + o).value = { formula: `COUNTIFS(${R}C3:C100000,"<>",${R}L3:L100000,"<>")` };
    } else {
      // Planilha consolidada geral (gerarPlanilhaGeral): não tem uma aba por
      // empresa, só "TODAS" com todo mundo junto — busca ali, filtrando
      // pela DATA e pela empresa dessa linha da tabela.
      //
      // Correção de 03/11/2026 (números exorbitantes no relatório geral): esta
      // tabela tem uma linha por dia E empresa, mas as fórmulas filtravam só
      // pela empresa. Com N dias, cada linha da empresa somava os N dias e o
      // TOTAL saía N vezes maior que o real (o subtítulo, calculado em JS,
      // seguia certo — daí a divergência visível na própria planilha).
      // Agora o critério inclui a coluna A (Data) de TODAS. SUMPRODUCT com
      // igualdade de texto no lugar de COUNTIFS: o COUNTIFS converte um critério
      // com cara de data ("03/11/2026") em número e deixaria de casar com a
      // célula de texto. A faixa é a das linhas que existem em TODAS (e não
      // 100000) para a planilha abrir rápido mesmo com muitas conferências.
      const ultimaTodas = deTodas + linhas.length - 1;
      const col = (c) => `TODAS!$${c}$${deTodas}:$${c}$${ultimaTodas}`;
      const doDiaEEmpresa =
        `(${col("A")}="${escaparFormula(lote.data)}")*(${col("B")}="${escaparFormula(chave)}")`;
      linha.getCell(3 + o).value = { formula: `SUMPRODUCT(${doDiaEEmpresa})` };
      linha.getCell(4 + o).value = { formula: `SUMPRODUCT(${doDiaEEmpresa},${col("I")})` };
      linha.getCell(5 + o).value = { formula: `SUMPRODUCT(${doDiaEEmpresa}*(${col("J")}<>"Sem conferir"))` };
      linha.getCell(6 + o).value = { formula: `SUMPRODUCT(${doDiaEEmpresa}*(${col("J")}="Sem conferir"))` };
      linha.getCell(7 + o).value = { formula: `SUMPRODUCT(${doDiaEEmpresa}*(${col("L")}<>""))` };
    }
    l++;
  }
  const total = ws.getRow(l);
  total.getCell(1).value = "TOTAL";
  for (const n of [3, 4, 5, 6, 7]) {
    const col = letraColuna(n + o);
    total.getCell(col).value = { formula: `SUM(${col}9:${col}${l - 1})` };
  }
  const fimLotes = l;

  const inicioStatus = l + 3;
  titulo(inicioStatus - 1, "POR STATUS NO PERÍODO", 12);
  cabecalho(inicioStatus, o
    ? ["Status", "", "", "Qtde", "Valor (R$)", "% do valor"]
    : ["Status", "", "Qtde", "Valor (R$)", "% do valor"]);
  l = inicioStatus + 1;
  // Mesmo pedido do Rocha em 23/09/2026 aplicado aqui: Qtde/Valor por
  // fórmula em vez de número já calculado. Diferente do quadro "POR DIA E
  // EMPRESA", este quadro não é por empresa — é o total do período inteiro
  // por status — então não tem aba própria pra buscar: sempre lê a aba
  // "TODAS", que gerarPlanilhaGeral() e imprimirDia() sempre escrevem (com
  // ou sem abas por empresa). "% do valor" divide pelo próprio TOTAL de
  // Valor (R$) do quadro acima (célula com fórmula também, ver "total"
  // logo abaixo) em vez de reusar valorTotal calculado em JS — assim toda
  // a cadeia, do valor de cada empresa até o percentual aqui embaixo,
  // deriva de fórmula, e o Excel mesmo garante que os dois batem.
  const refTotalValor = `$${letraColuna(4 + o)}$${fimLotes}`;
  for (const nome of [...STATUS.map((x) => x.valor), "Sem conferir"]) {
    const doStatus = linhas.filter((x) => x.status === nome);
    if (!doStatus.length) continue;
    const linha = ws.getRow(l);
    linha.getCell(1).value = nome;
    const critStatus = `"${escaparFormula(nome)}"`;
    linha.getCell(3 + o).value = { formula: `COUNTIF(TODAS!$J$${deTodas}:$J$100000,${critStatus})` };
    linha.getCell(4 + o).value = { formula:
      `SUMIF(TODAS!$J$${deTodas}:$J$100000,${critStatus},TODAS!$I$${deTodas}:$I$100000)` };
    linha.getCell(5 + o).value = { formula: `IFERROR(${letraColuna(4 + o)}${l}/${refTotalValor},0)` };
    if (COR_STATUS[nome]) {
      linha.getCell(1).font = { name: "Calibri", size: 11, bold: true, color: { argb: COR_STATUS[nome] } };
    }
    l++;
  }

  const hair = { bottom: { style: "hair", color: { argb: CINZA_LINHA } } };
  for (let n = 9; n < l; n++) {
    const linha = ws.getRow(n);
    linha.eachCell((c, i) => {
      if (!c.font) c.font = { name: "Calibri", size: 11 };
      c.border = hair;
      if (i >= 3 + o) c.alignment = { horizontal: "center" };
      if (i === 4 + o) { c.numFmt = "#,##0.00"; c.alignment = { horizontal: "right" }; }
    });
    if (n >= inicioStatus + 1) {
      linha.getCell(5 + o).numFmt = "0.0%";
      if (o) for (const i of [2, 3]) linha.getCell(i).border = hair;   // linha contínua sob "Status"
    }
  }
  // A linha TOTAL leva borda de cima azul (separando das empresas) — mas o
  // loop acima já tinha desenhado a borda de baixo cinza (fechando a
  // tabela). c.border = {...} SUBSTITUI o objeto inteiro, então sem
  // reaplicar o bottom aqui a borda de baixo do TOTAL desaparecia e a
  // tabela ficava "aberta" na última linha — achado pelo Rocha em
  // 23/09/2026, junto com o pedido de fórmula no quadro de status.
  const bordaTotal = { top: { style: "thin", color: { argb: AZUL } }, bottom: { style: "hair", color: { argb: CINZA_LINHA } } };
  const lt = ws.getRow(fimLotes);
  lt.eachCell((c) => {
    c.font = { name: "Calibri", size: 11, bold: true };
    c.border = bordaTotal;
  });
  if (o) lt.getCell(2).border = bordaTotal;
  lt.getCell(4 + o).numFmt = "#,##0.00";

  if (plano) {
    ws.pageSetup.printArea = `A1:${letraColuna(7 + o)}${l - 1}`;   // o papel não muda
    const rp = ws.getRow(l + 1);                                   // atalho p/ PARAMETROS, oculto
    rp.getCell(1).value = linkAba("PARAMETROS");
    rp.getCell(1).font = fonteLink;
    rp.getCell(2).value = "Padrão de nomes das abas por empresa";
    rp.hidden = true;
  }
  return ws;
}

/** Aba de referência (oculta) com o mapeamento usado. Conta quantas solicitações casam com cada
 *  chave e mostra as que ficaram sem mapeamento (deve ser 0). */
function abaParametros(wb, plano, totalLinhas) {
  const ws = wb.addWorksheet("PARAMETROS", { state: "hidden", views: [{ showGridLines: false }] });
  ws.columns = [{ width: 22 }, { width: 34 }, { width: 16 }, { width: 26 }];
  barraNavegacao(ws, plano, "PARAMETROS", 4);
  ws.getCell("A3").value = "PARÂMETROS — NOMES DAS ABAS POR EMPRESA";
  ws.getCell("A3").font = { name: "Calibri", size: 12, bold: true, color: { argb: AZUL } };
  ws.getCell("A4").value = "Referência do padrão usado para nomear as abas. Empresa sem solicitações no dia não gera aba.";
  ws.getCell("A4").font = { name: "Calibri", size: 10, color: { argb: "FF808080" } };
  const cab = ws.getRow(6);
  ["Empresa", "Palavra-chave no nome da empresa", "Nome da aba", "Solicitações em TODAS"]
    .forEach((t, i) => (cab.getCell(i + 1).value = t));
  cab.height = 32;
  for (let i = 1; i <= 4; i++) {
    const c = cab.getCell(i);
    c.font = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
    c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: AZUL } };
    c.alignment = { vertical: "middle", horizontal: i <= 2 ? "left" : "center", wrapText: true };
  }
  const hair = { bottom: { style: "hair", color: { argb: CINZA_LINHA } } };
  const fim = 2 + totalLinhas;                      // última linha de dados em TODAS
  ABAS_EMPRESA.forEach((e, i) => {
    const r = 7 + i;
    const linha = ws.getRow(r);
    linha.getCell(1).value = e.nome;
    linha.getCell(2).value = e.chave;
    linha.getCell(3).value = e.aba;
    linha.getCell(4).value = { formula: `COUNTIF(TODAS!$B$3:$B$${fim},"*"&B${r}&"*")` };
    for (let c = 1; c <= 4; c++) {
      const cel = linha.getCell(c);
      cel.font = { name: "Calibri", size: 11 };
      cel.border = hair;
      if (c >= 3) cel.alignment = { horizontal: "center" };
    }
  });
  const ult = 6 + ABAS_EMPRESA.length;
  const tm = ws.getRow(ult + 1), sm = ws.getRow(ult + 2);
  tm.getCell(1).value = "Total mapeado";
  tm.getCell(4).value = { formula: `SUM(D7:D${ult})` };
  sm.getCell(1).value = "Sem mapeamento (deve ser 0)";
  sm.getCell(4).value = { formula: `COUNTA(TODAS!$B$3:$B$${fim})-D${ult + 1}` };
  for (const linha of [tm, sm]) {
    linha.getCell(1).font = { name: "Calibri", size: 11, bold: true };
    linha.getCell(4).font = { name: "Calibri", size: 11, bold: true };
    linha.getCell(4).alignment = { horizontal: "center" };
  }
  ws.addConditionalFormatting({
    ref: `D${ult + 2}`,
    rules: [{ type: "cellIs", operator: "notEqual", formulae: [0],
              style: { font: { bold: true, color: { argb: "FFB91C1C" } } } }],
  });
  return ws;
}

/** Atualiza a linha do rodapé da tela do relatório. */
function renderRodapeGeral() {
  const caixa = $("rodape-upload");
  if (!caixa) return;
  caixa.classList.toggle("oculto", !lotesSalvos().length);
}

async function gerarPlanilhaGeral() {
  const btn = $("btn-planilha-geral");
  const rotulo = btn.textContent;
  const aviso = (t, erro) => {
    $("upload-msg").innerHTML = `<div class="alerta${erro ? " erro" : ""}">${t}
      <button class="alerta__x" id="btn-fecha-planilha-geral" title="Dispensar">✕</button></div>`;
    $("btn-fecha-planilha-geral").onclick = () => { $("upload-msg").innerHTML = ""; };
  };
  btn.disabled = true; btn.textContent = "Gerando…";
  try {
    const { lotes, linhas } = await consolidarLotes();
    if (!linhas.length) throw avisoUsuario("não há conferência guardada");
    await carregarExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = "NOCTUS — Conferência de Pagamentos";
    wb.created = new Date();

    abaResumoGeral(wb, lotes, linhas);
    abaGeral(wb, "TODAS", linhas);
    const apontadas = linhas.filter((l) => l.apontamentos);
    if (apontadas.length) abaGeral(wb, "APONTAMENTOS", apontadas);

    const buffer = await wb.xlsx.writeBuffer();
    const datas = [...new Set(lotes.map((l) => l.data))].map((d) => d.replace(/\//g, "-"));
    const ref = datas.length > 1 ? `${datas[0]}_a_${datas[datas.length - 1]}` : datas[0];
    baixar(new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }), `Conferencias_Consolidado_${ref}.xlsx`);
    aviso("Planilha consolidada gerada.", false);
  } catch (e) {
    aviso(msgErro(e, "Não consegui gerar a planilha consolidada", MSG_FALHA_GERAL), true);
  } finally {
    btn.disabled = false; btn.textContent = rotulo;
  }
}

/** Gera a planilha Excel de um único dia — botão "Imprimir" na linha do dia
 *  da lista de conferências guardadas. Mesmo formato do consolidado geral
 *  (abaResumoGeral + abaGeral), só que filtrado para as empresas daquele dia e com
 *  uma aba por empresa (ver ABAS_EMPRESA). O consolidado geral não muda. */
async function imprimirDia(btn, data) {
  const rotulo = btn.textContent;
  const aviso = (t, erro) => {
    $("upload-msg").innerHTML = `<div class="alerta${erro ? " erro" : ""}">${t}
      <button class="alerta__x" id="btn-fecha-planilha-geral" title="Dispensar">✕</button></div>`;
    $("btn-fecha-planilha-geral").onclick = () => { $("upload-msg").innerHTML = ""; };
  };
  btn.disabled = true; btn.textContent = "Gerando…";
  try {
    const { lotes, linhas } = await consolidarLotes(data);
    const lotesDia = lotes.filter((l) => l.data === data);
    const linhasDia = linhas.filter((l) => l.data === data);
    if (!linhasDia.length) throw avisoUsuario(`não há conferência guardada para ${data}`);
    await carregarExcelJS();
    const wb = new ExcelJS.Workbook();
    wb.creator = "NOCTUS — Conferência de Pagamentos";
    wb.created = new Date();

    // Formato do "Imprimir" do dia: uma aba por empresa (nomes em ABAS_EMPRESA), sem a aba
    // APONTAMENTOS (a coluna Apontamentos segue nas abas) e com links entre as abas.
    const plano = planoAbasEmpresa(linhasDia);
    abaResumoGeral(wb, lotesDia, linhasDia, plano);
    abaGeral(wb, "TODAS", linhasDia, plano);
    for (const aba of plano.abas) {
      abaGeral(wb, aba, linhasDia.filter((l) => plano.porEmpresa.get(l.empresa) === aba), plano);
    }
    abaParametros(wb, plano, linhasDia.length).state = "hidden";

    const buffer = await wb.xlsx.writeBuffer();
    baixar(new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    }), `Conferencias_${data.replace(/\//g, "-")}.xlsx`);
    aviso(`Planilha de ${data} gerada.`, false);
  } catch (e) {
    aviso(msgErro(e, `Não consegui gerar a planilha de ${data}`, MSG_FALHA_GERAL), true);
  } finally {
    btn.disabled = false; btn.textContent = rotulo;
  }
}

/* ------------------------------------------------------------- servidor */
/**
 * Pedido do Rocha em 16/10/2026: "ao entrar em outra máquina, as conferências
 * têm que aparecer lá; sempre todos os dados devem ficar no servidor".
 *
 * Até aqui cada conferência existia SÓ no localStorage do navegador onde foi
 * feita: trocar de computador, limpar o navegador ou formatar a máquina
 * perdia tudo, sem aviso. Agora:
 *
 *   - toda gravação (gravarLote) continua indo primeiro para o navegador — a
 *     tela não espera a rede — e entra numa fila de envio ao Supabase
 *     (tabela conferencias_noctus, um registro por usuário + dia + empresa,
 *     cada usuário só enxerga as próprias pelas regras do banco);
 *   - ao abrir o módulo (e ao voltar para a aba, e a cada 2 minutos) o
 *     navegador baixa o que está no servidor e junta com o que tem;
 *   - ao clicar em "Conferir"/"Ver resumo" baixa a versão mais nova daquela
 *     conferência antes de abrir;
 *   - sem conexão, o salvamento fica pendente neste navegador e é enviado
 *     sozinho quando a conexão (ou o login) voltar. Um aviso no canto da tela
 *     mostra se está tudo no servidor ou se há algo pendente.
 *
 * Duas máquinas mexendo na mesma conferência: a junção (juntarLotes) é feita
 * POR S.N. — cada parecer leva o carimbo "em" (hora da última alteração) e
 * vale o mais recente. Assim conferir a S.N. 10 numa máquina e a S.N. 20 na
 * outra não faz uma apagar a outra. Lista de solicitações (relatório) vale a
 * do lote salvo por último.
 *
 * Remoção ("✕" na lista) vira um registro "excluido" no servidor, para a
 * outra máquina não ressuscitar a conferência na próxima sincronização.
 *
 * O servidor também guarda um histórico de auditoria (tabela
 * conferencias_noctus_hist, preenchida por gatilho no banco): cada parecer
 * alterado com o antes e o depois, quando a conferência foi criada e quando
 * foi removida.
 *
 * Correção de 20/10/2026 (o relatório de 21/10 não entrava até apagar o de
 * 09/09): o navegador guardava uma cópia de TODAS as conferências e o espaço
 * dele (~5 milhões de caracteres por site) encheu com 192 conferências. A
 * gravação falhava em silêncio e, como o envio lê a cópia local, também não
 * subia para o servidor. Além disso, a sincronização de 2 em 2 minutos
 * comparava o texto JSON local com o do servidor; o Postgres (jsonb) reordena
 * as chaves, então a comparação sempre dava "diferente" e TODAS as
 * conferências eram reenviadas a cada ciclo (milhões de linhas na auditoria).
 * Agora:
 *   - o servidor é a fonte da verdade; o navegador guarda um ÍNDICE leve de
 *     todas (data, empresa, totais) e uma cópia completa só das mais
 *     recentes, dentro de ORCAMENTO_LOCAL. As demais são baixadas ao abrir;
 *   - se o espaço acabar, saem primeiro as cópias mais antigas que já estão
 *     no servidor (nunca uma com envio pendente ou a que está aberta); se
 *     ainda assim não couber, a conferência fica em memória e vai direto
 *     para o servidor, com aviso no canto da tela;
 *   - a sincronização periódica baixa só o resumo (função
 *     noctus_conf_resumo no banco) e decide pela hora de gravação (salvoEm),
 *     não pelo texto; conteúdo só é comparado em forma canônica.
 */
const TABELA_CONF = "conferencias_noctus";
const CHAVE_PEND = "noctus.sync.pendentes";
const CHAVE_OTN_PEND = "noctus.sync.otn-pendente";
const CONFIG_OTN = "otn_historico";
const CHAVE_INDICE = "noctus.conferencia-indice";
/** Teto (em caracteres) das cópias completas guardadas neste navegador. */
const ORCAMENTO_LOCAL = 2000000;

const prefixoLocal = () => `${CHAVE}.${escopoUsuario()}.`;
const baseDaChave = (chave) => (chave.startsWith(prefixoLocal()) ? chave.slice(prefixoLocal().length) : null);
const chaveDaBase = (base) => prefixoLocal() + base;

/** Conferências que não couberam no navegador: ficam aqui até a página fechar. */
const memoria = new Map();

function lerJSON(chave) {
  try {
    const t = localStorage.getItem(chave) ?? memoria.get(chave) ?? null;
    return t ? JSON.parse(t) : null;
  } catch { return null; }
}

/** JSON com as chaves em ordem fixa, para comparar conteúdo (o jsonb reordena). */
function jsonCanonico(v) {
  if (Array.isArray(v)) return `[${v.map(jsonCanonico).join(",")}]`;
  if (v && typeof v === "object")
    return `{${Object.keys(v).filter((k) => v[k] !== undefined).sort()
      .map((k) => `${JSON.stringify(k)}:${jsonCanonico(v[k])}`).join(",")}}`;
  return JSON.stringify(v ?? null);
}
const mesmoConteudo = (a, b) => jsonCanonico(a) === jsonCanonico(b);

/** "21-10-2026.e15" → "2026-10-21", para ordenar da mais antiga para a mais nova. */
const dataDaBase = (base) => {
  const m = String(base).match(/^(\d{2})-(\d{2})-(\d{4})/);
  return m ? `${m[3]}-${m[2]}-${m[1]}` : "0000";
};

/* índice leve de todas as conferências do usuário (o servidor é a fonte) */
const chaveIndice = () => `${CHAVE_INDICE}.${escopoUsuario()}`;
function lerIndice() {
  try { return JSON.parse(localStorage.getItem(chaveIndice()) || "{}") || {}; } catch { return {}; }
}
function gravarIndice(ind) {
  const t = JSON.stringify(ind);
  try { localStorage.setItem(chaveIndice(), t); }
  catch {
    liberarEspaco(null, t.length, ind);
    try { localStorage.setItem(chaveIndice(), t); } catch { /* fica sem índice: lista usa as cópias locais */ }
  }
}
const resumoDoLote = (v) => ({
  meta: v.meta, total: (v.solicitacoes || []).length,
  feitos: Object.values(v.pareceres || {}).filter((p) => p?.status).length,
  aguardando: contarAguardando(v),
  salvoEm: v.salvoEm || 0,
});
/**
 * `srv` = salvoEm da versão que o servidor confirmadamente tem. Só uma cópia
 * com srv >= salvoEm local pode sair do navegador (ver candidatasDespejo).
 */
function atualizarIndice(base, v, srv) {
  if (!base) return;
  const ind = lerIndice();
  const antes = ind[base]?.srv;
  if (v) ind[base] = { ...resumoDoLote(v), srv: srv ?? antes ?? 0 }; else delete ind[base];
  gravarIndice(ind);
}

/** Cópias completas deste usuário que podem sair do navegador (já estão no servidor). */
function candidatasDespejo(exceto, ind = lerIndice()) {
  const pend = lerPendentes();
  const aberta = estado?.dados?.meta ? chaveLote(estado.dados) : null;
  const noServidor = (b) => {   // o servidor tem esta versão (ou uma mais nova)?
    const v = lerJSON(chaveDaBase(b));
    return !!v && (ind[b]?.srv || 0) >= (v.salvoEm || 0) && (ind[b]?.srv || 0) > 0;
  };
  return basesLocais()
    .filter((b) => !pend[b] && chaveDaBase(b) !== exceto && chaveDaBase(b) !== aberta &&
                   localStorage.getItem(chaveDaBase(b)) !== null && noServidor(b))
    .sort((a, b) => dataDaBase(a).localeCompare(dataDaBase(b)) || a.localeCompare(b));
}
/** Remove cópias antigas até sobrar `precisa` caracteres (ou acabarem as candidatas). */
function liberarEspaco(exceto, precisa, ind) {
  let liberado = 0;
  for (const base of candidatasDespejo(exceto, ind || lerIndice())) {
    if (liberado >= precisa) break;
    const chave = chaveDaBase(base);
    const t = localStorage.getItem(chave) || "";
    localStorage.removeItem(chave);   // segue listada pelo índice (só no servidor)
    liberado += t.length + chave.length;
  }
  return liberado;
}
/** Mantém as cópias completas dentro de ORCAMENTO_LOCAL (saem as mais antigas). */
function aparaCache(ind) {
  try {
    let total = 0;
    for (const b of basesLocais()) total += (localStorage.getItem(chaveDaBase(b)) || "").length;
    if (total > ORCAMENTO_LOCAL) liberarEspaco(null, total - ORCAMENTO_LOCAL, ind);
  } catch { /* segue */ }
}

let avisouSemEspaco = false;
/**
 * Grava uma conferência neste navegador. Sem espaço: libera cópias antigas e
 * tenta de novo; se ainda não couber, guarda em memória (o envio ao servidor
 * lê daqui também) e avisa. Devolve true se ficou no navegador.
 */
function gravarLocal(chave, valor) {
  const t = JSON.stringify(valor);
  for (let tentativa = 0; tentativa < 3; tentativa++) {
    try {
      localStorage.setItem(chave, t);
      memoria.delete(chave);
      return true;
    } catch (e) {
      if (!liberarEspaco(chave, t.length + chave.length)) break;
    }
  }
  memoria.set(chave, t);
  if (!avisouSemEspaco) { avisouSemEspaco = true; statusSync("sem-espaco"); }
  return false;
}
/** Remove a conferência deste navegador (cópia, memória e índice). */
function removerLocal(chave) {
  try { localStorage.removeItem(chave); } catch { /* nada a fazer */ }
  memoria.delete(chave);
  atualizarIndice(baseDaChave(chave), null);
}

/**
 * Garante a conferência completa: do navegador ou, se ela só estiver no
 * servidor, baixa (e guarda se couber). Null se não existir em lugar nenhum.
 */
async function garantirLocal(chave, prazo = 8000) {
  const local = lerJSON(chave);
  const base = baseDaChave(chave);
  if (local || !base) return local;
  try {
    const r = await comPrazo(baixarUm(base), prazo);
    if (r && !r.excluido && r.dados) { gravarLocal(chave, r.dados); return r.dados; }
  } catch (e) { /* sem conexão: segue como nova */ }
  return null;
}
const lerLocal = (base) => lerJSON(chaveDaBase(base));

function basesLocais() {
  const out = [];
  const pre = prefixoLocal();
  for (let k = 0; k < localStorage.length; k++) {
    const c = localStorage.key(k);
    if (c && c.startsWith(pre)) out.push(c.slice(pre.length));
  }
  return out;
}

/* fila de envio — por usuário, sobrevive a fechar o navegador */
const chavePend = () => `${CHAVE_PEND}.${escopoUsuario()}`;
function lerPendentes() {
  try { return JSON.parse(localStorage.getItem(chavePend()) || "{}") || {}; } catch { return {}; }
}
function gravarPendentes(p) {
  const t = JSON.stringify(p);
  try { localStorage.setItem(chavePend(), t); }
  catch {   // sem espaço: a fila não pode se perder, libera cópias antigas e tenta de novo
    liberarEspaco(null, t.length + 20000);
    try { localStorage.setItem(chavePend(), t); } catch { /* tenta no próximo */ }
  }
}
function marcarPendente(base, acao = "salvar", agendar = true) {
  if (!base) return;
  const p = lerPendentes();
  p[base] = { acao, t: Date.now() };
  gravarPendentes(p);
  if (agendar) agendarEnvio();
}

/* carimbo por S.N. — só nos pareceres que o conferente mudou de fato */
const canon = (p) => (p && typeof p === "object"
  ? JSON.stringify(p, Object.keys(p).filter((k) => k !== "em").sort()) : String(p ?? ""));
// parecer sem status, sem texto e sem apontamento oculto = "nunca mexido":
// passar pela solicitação sem conferir não pode apagar o que outro computador fez
const vazio = (p) => !p || (!p.status && !String(p.parecer || "").trim() && !(p.alertasOcultos || []).length);
function carimbarPareceres(novos, base) {
  const agora = Date.now();
  for (const [sn, p] of Object.entries(novos || {})) {
    if (!p || typeof p !== "object") continue;
    const a = base?.[sn];
    if ((a && canon(a) === canon(p)) || (vazio(a) && vazio(p))) { if (a?.em && !p.em) p.em = a.em; }
    else p.em = agora;
  }
}

/**
 * Junta duas versões do mesmo lote (dia + empresa). Pura.
 * - meta, solicitações e validação: as do lote salvo por último (salvoEm);
 * - pareceres: por S.N., o de carimbo "em" mais recente — mas um parecer da
 *   versão mais velha só vale se a solicitação não mudou entre as duas
 *   (mesma regra de mesclar(): parecer sobre R$ 10.000 não vale para R$ 15.000);
 * - removidas: as dos dois lados, sem repetir S.N.
 */
function juntarLotes(a, b) {
  if (!a) return b;
  if (!b) return a;
  const novo = (b.salvoEm || 0) > (a.salvoEm || 0) ? b : a;
  const velho = novo === a ? b : a;
  const sigN = new Map((novo.solicitacoes || []).map((s) => [s.sn, assinatura(s)]));
  const sigV = new Map((velho.solicitacoes || []).map((s) => [s.sn, assinatura(s)]));
  const pareceres = {};
  for (const sn of sigN.keys()) {
    const pn = novo.pareceres?.[sn];
    let pv = velho.pareceres?.[sn];
    if (pv && sigV.get(sn) !== sigN.get(sn)) pv = null;
    const p = !pv ? pn : !pn ? pv : ((pv.em || 0) > (pn.em || 0) ? pv : pn);
    if (p) pareceres[sn] = p;
  }
  const rem = new Map();
  for (const r of [...(velho.removidas || []), ...(novo.removidas || [])])
    if (r && !sigN.has(r.sn)) rem.set(r.sn, r);
  return { ...novo, pareceres, removidas: [...rem.values()],
           salvoEm: Math.max(a.salvoEm || 0, b.salvoEm || 0) };
}

/**
 * Grava um lote neste navegador (junto com o que já estava guardado) e põe
 * na fila do servidor. `base` = pareceres como estavam antes da edição,
 * para carimbar só o que mudou.
 */
function gravarLote(chave, lote, base) {
  carimbarPareceres(lote.pareceres, base);
  lote.salvoEm = Date.now();
  const guardado = lerJSON(chave);
  const final = guardado ? juntarLotes(guardado, lote) : lote;
  // a fila vem antes da cópia: se faltar espaço, liberarEspaco() já não
  // apaga esta conferência e o envio ao servidor lê da memória
  marcarPendente(baseDaChave(chave));
  gravarLocal(chave, final);
  atualizarIndice(baseDaChave(chave), final);
  return final;
}

/* acesso ao Supabase com o login do NOCTUS */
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
async function servidor(caminho, opcoes = {}, tentouRenovar = false) {
  const token = await tokenServidor();
  if (!token) throw new Error("sem-login");
  const r = await fetch(`${SB_URL}/rest/v1/${caminho}`, {
    ...opcoes,
    headers: { apikey: SB_KEY, Authorization: `Bearer ${token}`, "Content-Type": "application/json",
               ...(opcoes.headers || {}) },
  });
  if (r.status === 401 && !tentouRenovar) {
    if (await renovarSessao()) return servidor(caminho, opcoes, true);
    throw new Error("sem-login");
  }
  if (!r.ok) throw new Error(`HTTP ${r.status}`);
  return r;
}
async function baixarTodos() {
  const r = await servidor(`${TABELA_CONF}?select=chave,dados,excluido`);
  return r.json();
}
/** Só o resumo (data, empresa, totais, hora de gravação): poucos KB em vez de MB. */
async function baixarResumo() {
  const r = await servidor(`rpc/noctus_conf_resumo`, { method: "POST", body: "{}" });
  return r.json();
}
async function baixarUm(base) {
  const r = await servidor(`${TABELA_CONF}?select=chave,dados,excluido&chave=eq.${encodeURIComponent(base)}`);
  const [linha] = await r.json();
  return linha || null;
}
async function enviarAoServidor(base, dados, excluido = false) {
  const token = await tokenServidor();
  const uid = token && idDoToken(token);
  if (!uid) throw new Error("sem-login");
  await servidor(`${TABELA_CONF}?on_conflict=auth_user_id,chave`, {
    method: "POST",
    headers: { Prefer: "resolution=merge-duplicates,return=minimal" },
    body: JSON.stringify({ auth_user_id: uid, chave: base, dados, excluido }),
  });
}
const comPrazo = (promessa, ms) => Promise.race([
  promessa, new Promise((_, falha) => setTimeout(() => falha(new Error("prazo")), ms))]);

/* aviso discreto no canto da tela */
let estadoSync = "";
/**
 * Pedido do Rocha em 16/10/2026: botão para ocultar o "Tudo salvo no
 * servidor". O ✕ no aviso verde (e no "Salvando…") esconde esses dois de vez
 * — volta em Configurações > Aparência. Os avisos de PROBLEMA (sem conexão,
 * sessão expirada) nunca ficam ocultos para sempre: o ✕ só dispensa aquele
 * aviso, e ele volta se o problema voltar depois de resolvido.
 */
const CHAVE_OCULTAR_OK = "noctus.aviso-salvo-oculto";
const CHAVE_SECOES_OCULTAS = "noctus.cfg.secoes-ocultas";
const CHAVE_ULTIMA_COPIA = "noctus.copia.ultima";   // data da última cópia de segurança baixada
const avisoOkOculto = () => localStorage.getItem(CHAVE_OCULTAR_OK) === "1";
let avisoDispensado = null;

function statusSync(estadoNovo) {
  if (estadoNovo !== avisoDispensado) avisoDispensado = null;
  estadoSync = estadoNovo;
  let el = $("sync-status");
  if (!el) {
    const css = document.createElement("style");
    css.textContent = `#sync-status{position:fixed;left:12px;bottom:12px;z-index:60;max-width:min(92vw,440px);
      display:flex;align-items:flex-start;gap:.5rem;
      padding:.4rem .5rem .4rem .75rem;border-radius:999px;font-size:.75rem;line-height:1.35;
      border:1px solid var(--color-border);background:var(--color-surface);color:var(--color-text-secondary);
      box-shadow:0 6px 18px rgba(0,0,0,.25)}
      #sync-status[hidden]{display:none}
      #sync-status.ok{color:var(--color-green);border-color:var(--color-green)}
      #sync-status.aviso{color:var(--color-warn);border-color:var(--color-warn-border);border-radius:12px}
      #sync-status.erro{color:var(--color-error);border-color:var(--color-error-border);border-radius:12px}
      #sync-status a{color:inherit}
      #sync-status .sync-x{appearance:none;border:0;background:none;color:inherit;opacity:.7;cursor:pointer;
        font:inherit;line-height:1;padding:.1rem .25rem;border-radius:4px;flex-shrink:0}
      #sync-status .sync-x:hover{opacity:1;background:var(--color-surface-raised)}
      @media print{#sync-status{display:none}}`;
    document.head.appendChild(css);
    el = document.createElement("div");
    el.id = "sync-status";
    el.setAttribute("role", "status");
    document.body.appendChild(el);
    el.addEventListener("click", (ev) => {
      if (!ev.target.closest(".sync-x")) return;
      if (estadoSync === "ok" || estadoSync === "enviando") mudarPrefs({ avisoSalvoOculto: true });
      else avisoDispensado = estadoSync;
      el.hidden = true;
    });
  }
  const tranquilo = estadoNovo === "ok" || estadoNovo === "enviando";
  el.hidden = (tranquilo && avisoOkOculto()) || avisoDispensado === estadoNovo;
  const textos = {
    enviando: ["", "Salvando no servidor…"],
    ok: ["ok", "✓ Tudo salvo no servidor"],
    offline: ["aviso", "Sem conexão com o servidor. Está salvo neste computador e será enviado sozinho quando a conexão voltar."],
    "sem-espaco": ["aviso", "Este navegador está sem espaço: a conferência foi mantida em memória e enviada direto ao servidor. Não feche a página até aparecer “Tudo salvo no servidor”."],
    "sem-login": ["erro", `Sessão expirada: o que você fizer fica neste computador até <a href="../#/login">entrar de novo no NOCTUS</a>.`],
  };
  const [classe, texto] = textos[estadoNovo] || textos.ok;
  el.className = classe;
  el.innerHTML = `<span>${texto}</span><button type="button" class="sync-x" title="${
    tranquilo ? "Ocultar este aviso (volta em Configurações)" : "Dispensar este aviso"}" aria-label="Ocultar aviso">✕</button>`;
}

/* -------------------------------------------------- preferências do usuário */
/**
 * Pedido do Rocha em 16/10/2026: tema claro/escuro em Configurações, cada
 * usuário escolhe o seu (o escuro continua o padrão) e vale para o NOCTUS
 * inteiro. A escolha fica no navegador (chave "noctus.tema", lida já no
 * <head> de cada página para não piscar escuro antes de clarear) E no
 * servidor (tabela preferencias_noctus), para acompanhar o usuário em
 * qualquer computador. O painel principal aplica a do servidor ao entrar.
 */
const CHAVE_TEMA = "noctus.tema";
const CHAVE_PREFS_PEND = "noctus.sync.prefs-pendente";
/**
 * Correção de 16/10/2026 (pedido do Rocha: "mudo para o claro, saio, entro de
 * novo e volta para o escuro"). As preferências não tinham hora: quem lia por
 * último ganhava. A versão do servidor (ainda "escuro") podia chegar DEPOIS da
 * escolha feita na tela e desfazê-la — e aí era o "escuro" que subia de volta.
 * Agora cada escolha leva a hora em que foi feita ("em"), e só a mais recente
 * vale, venha do servidor ou deste navegador.
 */
const CHAVE_PREFS_EM = "noctus.prefs.em";
const aplicarTema = (t) => { document.documentElement.dataset.tema = t === "claro" ? "claro" : "escuro"; };
const chaveAnuncioVisto = () => `noctus.anuncio.visto.${escopoUsuario()}`;   // por usuário: PC compartilhado
const lerPrefsLocais = () => ({
  tema: localStorage.getItem(CHAVE_TEMA) === "claro" ? "claro" : "escuro",
  avisoSalvoOculto: avisoOkOculto(),
  anuncioVisto: localStorage.getItem(chaveAnuncioVisto()) === "1",
  secoesOcultas: lerSecoesOcultas(),
  ultimaCopia: Number(localStorage.getItem(CHAVE_ULTIMA_COPIA)) || 0,
  em: Number(localStorage.getItem(CHAVE_PREFS_EM)) || 0,
});
function lerSecoesOcultas() {
  try {
    const v = JSON.parse(localStorage.getItem(CHAVE_SECOES_OCULTAS) || "[]");
    return Array.isArray(v) ? v.filter((x) => typeof x === "string").slice(0, 20) : [];
  } catch { return []; }
}
function gravarPrefsLocais(p) {
  try {
    if (p.tema === "claro" || p.tema === "escuro") localStorage.setItem(CHAVE_TEMA, p.tema);
    if (typeof p.avisoSalvoOculto === "boolean") localStorage.setItem(CHAVE_OCULTAR_OK, p.avisoSalvoOculto ? "1" : "0");
    if (p.anuncioVisto === true) localStorage.setItem(chaveAnuncioVisto(), "1");   // visto nunca volta a "não visto"
    if (Array.isArray(p.secoesOcultas)) localStorage.setItem(CHAVE_SECOES_OCULTAS, JSON.stringify(p.secoesOcultas.slice(0, 20)));
    if (Number(p.ultimaCopia) > 0) localStorage.setItem(CHAVE_ULTIMA_COPIA, String(Number(p.ultimaCopia)));
    if (p.em) localStorage.setItem(CHAVE_PREFS_EM, String(p.em));
  } catch { /* sem espaço */ }
  aplicarTema(lerPrefsLocais().tema);
}
/** Mudança feita pelo usuário: aplica na hora e põe na fila do servidor. */
function mudarPrefs(p) {
  gravarPrefsLocais({ ...p, em: Date.now() });
  try { localStorage.setItem(CHAVE_PREFS_PEND, "1"); } catch { /* sem espaço */ }
  agendarEnvio(200);
}
async function enviarPrefs() {
  const token = await tokenServidor();
  const uid = token && idDoToken(token);
  if (!uid) throw new Error("sem-login");
  await servidor(`preferencias_noctus?on_conflict=auth_user_id`, {
    method: "POST",
    headers: { Prefer: "resolution=merge-duplicates,return=minimal" },
    body: JSON.stringify({ auth_user_id: uid, prefs: lerPrefsLocais() }),
  });
}
async function sincronizarPrefs() {
  try {
    if (localStorage.getItem(CHAVE_PREFS_PEND) === "1") return enviarPendentes();
    const r = await servidor(`preferencias_noctus?select=prefs`);
    const [linha] = await r.json();
    // o usuário pode ter mudado algo enquanto a resposta vinha: a escolha dele manda
    if (localStorage.getItem(CHAVE_PREFS_PEND) === "1") return enviarPendentes();
    const local = lerPrefsLocais();
    if (linha?.prefs && (Number(linha.prefs.em) || 0) >= local.em) {
      gravarPrefsLocais(linha.prefs);   // a do servidor é a mais recente (ex.: mudou em outro computador)
      if (estadoSync) statusSync(estadoSync);
      if (telaAtual === "config") { renderAparencia(); renderCopiaInfo(); }
    } else {
      await enviarPrefs();   // a deste navegador é mais recente (ou o servidor ainda não tem): sobe
    }
  } catch (e) { /* segue com o que está neste navegador */ }
}

/** Configurações > Aparência: marca o tema atual e o aviso de salvamento. */
function renderAparencia() {
  const { tema, avisoSalvoOculto } = lerPrefsLocais();
  document.querySelectorAll("#cfg-aparencia [data-tema]").forEach((b) =>
    b.setAttribute("aria-checked", String(b.dataset.tema === tema)));
  const chk = $("cfg-aviso-salvo");
  if (chk) chk.checked = !avisoSalvoOculto;
  renderSecoesOcultas();
}

/**
 * Pedido do Rocha (22/10/2026): cada seção das Configurações — menos Aparência e
 * o aviso "Tudo salvo", que ficam sempre abertos — ganha um botão para ocultar
 * e mostrar. Fica oculta só a parte de dentro; o título continua ali para
 * reabrir. A escolha vai junto das outras preferências (servidor), então vale
 * em qualquer computador. Seção oculta não busca dados (lista de usuários):
 * só busca quando for aberta.
 */
function secaoOculta(id) { return lerSecoesOcultas().includes(id); }
function renderSecoesOcultas() {
  const ocultas = lerSecoesOcultas();
  document.querySelectorAll("#tela-config [data-secao]").forEach((sec) => {
    let btn = sec.querySelector(":scope > .cfg-recolher");
    if (!btn) {
      btn = document.createElement("button");
      btn.type = "button";
      btn.className = "cfg-recolher";
      btn.innerHTML = `<span class="cfg-recolher__txt"></span><svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><path d="M4 6l4 4 4-4" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
      btn.onclick = () => alternarSecao(sec.dataset.secao);
      sec.prepend(btn);
    }
    const oculta = ocultas.includes(sec.dataset.secao);
    const titulo = sec.querySelector(".config-item__texto strong")?.textContent || "seção";
    sec.classList.toggle("config-item--recolhido", oculta);
    btn.setAttribute("aria-expanded", String(!oculta));
    btn.setAttribute("aria-label", `${oculta ? "Mostrar" : "Ocultar"} ${titulo}`);
    btn.querySelector(".cfg-recolher__txt").textContent = oculta ? "Mostrar" : "Ocultar";
  });
}
function alternarSecao(id) {
  const atuais = lerSecoesOcultas();
  const abrindo = atuais.includes(id);
  mudarPrefs({ secoesOcultas: abrindo ? atuais.filter((x) => x !== id) : [...atuais, id] });
  renderSecoesOcultas();
  if (abrindo && id === "usuarios") carregarUsuarios();
}
function falhaSync(e) {
  if (e?.message !== "sem-login") registrarErro(e, "sincronização das conferências com o servidor");
  statusSync(e?.message === "sem-login" ? "sem-login" : "offline");
}

/* envio da fila */
let enviando = false, reenviar = false, timerEnvio = null;
function agendarEnvio(ms = 1200) {
  clearTimeout(timerEnvio);
  timerEnvio = setTimeout(enviarPendentes, ms);
}
async function enviarPendentes() {
  if (enviando) { reenviar = true; return; }
  const pend = lerPendentes();
  const otnPendente = localStorage.getItem(CHAVE_OTN_PEND) === "1";
  const prefsPendente = localStorage.getItem(CHAVE_PREFS_PEND) === "1";
  if (!Object.keys(pend).length && !otnPendente && !prefsPendente) { if (estadoSync !== "sem-login") statusSync("ok"); return; }
  enviando = true;
  statusSync("enviando");
  try {
    for (const [base, item] of Object.entries(pend)) {
      if (item.acao === "excluir") {
        await enviarAoServidor(base, { salvoEm: item.t }, true);
      } else {
        const local = lerLocal(base);
        if (local) {
          const remoto = await baixarUm(base);
          let final = local;
          if (remoto?.excluido && (remoto.dados?.salvoEm || 0) > (local.salvoEm || 0)) {
            // removida em outra máquina DEPOIS deste salvamento: vale a remoção
            removerLocal(chaveDaBase(base));
            if (telaAtual === "upload") renderRetomar();
            final = null;
          } else if (remoto && !remoto.excluido) {
            final = juntarLotes(local, remoto.dados);
            if (mesmoConteudo(final, remoto.dados)) {          // servidor já tem isto
              atualizarIndice(base, local, remoto.dados.salvoEm || 0);
              final = null;
            } else if (!mesmoConteudo(final, local)) {
              gravarLocal(chaveDaBase(base), final);
              atualizarIndice(base, final);
            }
          }
          if (final) {
            await enviarAoServidor(base, final, false);
            atualizarIndice(base, final, final.salvoEm || 0);
          }
        }
      }
      const atual = lerPendentes();
      if (atual[base]?.t === item.t) { delete atual[base]; gravarPendentes(atual); }
    }
    if (otnPendente) { await enviarOtn(lerHistoricoOtn()); localStorage.removeItem(CHAVE_OTN_PEND); }
    if (prefsPendente) { await enviarPrefs(); localStorage.removeItem(CHAVE_PREFS_PEND); }
    statusSync(Object.keys(lerPendentes()).length ? "enviando" : "ok");
  } catch (e) {
    falhaSync(e);
  } finally {
    enviando = false;
    if (reenviar) { reenviar = false; agendarEnvio(300); }
  }
}

/* sincronização completa: baixa tudo do servidor e junta com este navegador */
let sincronizando = false;
async function sincronizarTudo() {
  if (sincronizando || escopoUsuario() === "sem-login") {
    if (escopoUsuario() === "sem-login") statusSync("sem-login");
    return;
  }
  sincronizando = true;
  try {
    // só o resumo; a conferência completa é baixada apenas quando a cópia
    // deste navegador está atrás da do servidor (salvoEm menor)
    const remotos = await baixarResumo();
    const noServidor = new Set();
    const pend = lerPendentes();
    const indiceAntes = jsonCanonico(lerIndice());
    const indice = {};
    let mudouLocal = false;
    for (const r of remotos) {
      noServidor.add(r.chave);
      const chave = chaveDaBase(r.chave);
      const local = lerJSON(chave);
      const salvoRemoto = Number(r.salvo_em) || 0;
      if (r.excluido) {
        if (local && pend[r.chave]?.acao !== "salvar" && (local.salvoEm || 0) <= salvoRemoto) {
          removerLocal(chave);
          mudouLocal = true;
        } else if (local) {
          indice[r.chave] = { ...resumoDoLote(local), srv: 0 };
          marcarPendente(r.chave, "salvar", false);   // recriada aqui depois da remoção: reenvia
        }
        continue;
      }
      indice[r.chave] = { meta: r.meta, total: r.total, feitos: r.feitos, aguardando: r.aguardando || 0, salvoEm: salvoRemoto, srv: salvoRemoto };
      if (!local) continue;                          // só no servidor: abre sob demanda
      const salvoLocal = local.salvoEm || 0;
      if (salvoRemoto > salvoLocal) {
        const um = await baixarUm(r.chave);
        if (!um || um.excluido || !um.dados) continue;
        const final = juntarLotes(local, um.dados);
        if (!mesmoConteudo(final, um.dados)) {
          // este navegador tinha parecer mais novo que o servidor não tem:
          // carimba a hora para os outros computadores buscarem a junção
          final.salvoEm = Date.now();
          marcarPendente(r.chave, "salvar", false);
        }
        gravarLocal(chave, final);
        indice[r.chave] = { ...resumoDoLote(final), srv: salvoRemoto };
        mudouLocal = true;
      } else if (salvoLocal > salvoRemoto) {
        indice[r.chave] = { ...resumoDoLote(local), srv: salvoRemoto };
        if (!pend[r.chave]) marcarPendente(r.chave, "salvar", false);   // gravado aqui, não subiu
      }
    }
    // o que só existe neste navegador (conferências de antes desta versão,
    // ou feitas sem conexão) sobe agora
    for (const base of basesLocais())
      if (!noServidor.has(base)) {
        const v = lerLocal(base);
        if (v) indice[base] = { ...resumoDoLote(v), srv: 0 };
        if (!pend[base]) marcarPendente(base, "salvar", false);
      }
    aparaCache(indice);   // antes do índice: com o navegador cheio, ele só cabe depois
    if (jsonCanonico(indice) !== indiceAntes) { gravarIndice(indice); mudouLocal = true; }
    if (mudouLocal && telaAtual === "upload") renderRetomar();
    await enviarPendentes();
  } catch (e) {
    falhaSync(e);
  } finally {
    sincronizando = false;
  }
}

/** "Conferir"/"Ver resumo": pega a versão mais nova do servidor antes de abrir. */
async function abrirLote(chave, destino) {
  const base = baseDaChave(chave);
  try { await comPrazo(carregarCadastros(servidor), 8000); } catch { /* sem conexão: vale o apontamento já salvo */ }
  if (base) {
    try {
      const r = await comPrazo(baixarUm(base), 8000);
      const local = lerJSON(chave);
      if (r?.excluido && (!local || (local.salvoEm || 0) <= (r.dados?.salvoEm || 0))) {
        removerLocal(chave);
        renderRetomar();
        $("upload-msg").innerHTML = `<div class="alerta erro">Esta conferência foi removida em outro computador.</div>`;
        return;
      }
      if (r && !r.excluido) {
        const final = juntarLotes(local, r.dados);
        if (!local || !mesmoConteudo(final, local)) gravarLocal(chave, final);
        if (local && !mesmoConteudo(final, r.dados)) marcarPendente(base, "salvar");
        atualizarIndice(base, final, r.dados.salvoEm || 0);
      }
    } catch (e) { /* sem conexão: abre o que está neste navegador */ }
  }
  if (!lerJSON(chave)) {
    $("upload-msg").innerHTML = `<div class="alerta erro">Não consegui abrir esta conferência:
      ela está guardada no servidor e não houve resposta. Verifique a conexão e tente de novo.</div>`;
    return;
  }
  carregar(chave, destino);
}

/* OTN: configuração do administrador, a mesma para todos os usuários */
async function enviarOtn(hist) {
  await servidor(`config_noctus?on_conflict=chave`, {
    method: "POST",
    headers: { Prefer: "resolution=merge-duplicates,return=minimal" },
    body: JSON.stringify({ chave: CONFIG_OTN, valor: hist }),
  });
}
async function sincronizarOtn() {
  try {
    const r = await servidor(`config_noctus?select=valor&chave=eq.${CONFIG_OTN}`);
    const [linha] = await r.json();
    if (linha?.valor && typeof linha.valor === "object" && localStorage.getItem(CHAVE_OTN_PEND) !== "1") {
      const antes = JSON.stringify(lerHistoricoOtn());
      gravarHistoricoOtn(linha.valor);
      if (JSON.stringify(lerHistoricoOtn()) !== antes) {
        recalcularPoderes();
        renderAvisoOtn();
      }
    } else if (!linha && ehAdmin()) {
      await enviarOtn(lerHistoricoOtn());   // primeira vez: o histórico do admin vira o oficial
    }
  } catch (e) { /* segue com o OTN guardado neste navegador */ }
}

let prefsCarregadas = Promise.resolve();
function iniciarSincronizacao() {
  prefsCarregadas = sincronizarPrefs();
  carregarCadastros(servidor).then(() => {
    if (estado.dados) { recalcularPoderes(); if (telaAtual === "revisao") render(); }
  }).catch((e) => {
    // usuário novo, ainda não liberado: avisa logo ao abrir, antes de a pessoa escolher o relatório
    if (e?.naoLiberado) $("upload-msg").innerHTML = `<div class="alerta erro">${escAnexo(e.message)}</div>`;
  });
  sincronizarOtn();
  sincronizarTudo();
  setInterval(() => { if (Object.keys(lerPendentes()).length) enviarPendentes(); }, 30 * 1000);
  setInterval(() => { if (document.visibilityState === "visible") sincronizarTudo(); }, 2 * 60 * 1000);
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible") sincronizarTudo();
  });
  window.addEventListener("online", () => sincronizarTudo());
}

/** O admin mudou o OTN: vai para o servidor (com fila, se estiver sem conexão). */
function otnParaServidor() {
  try { localStorage.setItem(CHAVE_OTN_PEND, "1"); } catch { /* sem espaço */ }
  agendarEnvio(200);
}

/* ------------------------------------------------------------------------- início */
migrarChaves();
migrarOtn();
ligarVoltar();
ligarAnuncio();
ligarConfig();
renderAvisoOtn();
ligarUpload();
$("btn-planilha-geral").onclick = gerarPlanilhaGeral;
ligarRevisao();
ligarAnexos();
ligarResumo();
ligarRenovacaoDeSessao();
iniciarSincronizacao();
if (new URLSearchParams(location.search).get("config") === "1") {
  configAbertaViaHome = true;
  abrirConfig();
  document.documentElement.classList.remove("abrindo-config");   // 03/11/2026: a tela de envio só ficou escondida até aqui
} else {
  anuncioPrimeiraVez();
}
