/**
 * Guia do Controlador Bancário — NOCTUS (01/12/2026).
 *
 * Privacidade: o texto do guia (nomes, limites de alçada, regras de acesso) NÃO está no repositório público.
 * O que está lá é o arquivo guia.dados: o HTML do guia compactado (gzip) e criptografado com AES-256-GCM.
 * A chave fica só no Supabase (tabela controle_bancario_guia_chave_noctus), que só o administrador consegue ler
 * (RLS com noctus_eh_admin(); ninguém grava pela API). Sem login de administrador, o arquivo é ilegível.
 *
 * Formato de guia.dados: "NCG1" (4 bytes) + versão da chave (1 byte) + IV (12 bytes) + texto cifrado com a marca GCM.
 * Os 5 primeiros bytes entram como dado autenticado (AAD): trocar a versão invalida o arquivo.
 *
 * Aviso para quem mexer: este arquivo é idêntico em controle-bancario/ e controle-bancario-homolog/. O guia.dados fica
 * só em controle-bancario/ (a homologação lê o mesmo arquivo), por isso o caminho é resolvido a partir daqui.
 * Nenhuma mensagem mostra texto técnico: o detalhe vai para o registro de erros (NoctusErros).
 */
const SB_URL = "https://wyyqjlwzphlhnplmirlg.supabase.co";
const SB_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Ind5eXFqbHd6cGhsaG5wbG1pcmxnIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODQyMTU0MDcsImV4cCI6MjA5OTc5MTQwN30.8TEY_BZAm7P9vwuU0Eh5jzw6rgzcPOpTXk_gBU5FQJc";
const CHAVE_SESSAO = "sipep.session";
const TABELA_CHAVE = "controle_bancario_guia_chave_noctus";
const ARQUIVO = new URL("../controle-bancario/guia.dados", import.meta.url);
const MAGIA = [0x4e, 0x43, 0x47, 0x31]; // "NCG1"

const $ = (id) => document.getElementById(id);

function registrarErro(e, oQueFalhou) {
  try { window.NoctusErros?.registrar(e, oQueFalhou); } catch { /* sem registro, segue */ }
}

/* ------------------------------------------------------------ sessão (mesmo login do NOCTUS) */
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
function ehAdminNoNavegador() {
  const u = sessaoGravada()?.user;
  return !!u && Array.isArray(u.roles) && u.roles.includes("admin");
}
/** "sim", "nao" ou "falha" (sem comunicação). Quem decide é o servidor (noctus_eh_admin()). */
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

/* ------------------------------------------------------------ avisos (sempre em português, sem texto técnico) */
function aviso(titulo, texto, { tentar = false, voltar = true } = {}) {
  $("guia-quadro").classList.add("oculto");
  $("guia-aviso").classList.remove("oculto");
  $("guia-aviso-titulo").textContent = titulo;
  $("guia-aviso-texto").textContent = texto;
  $("guia-tentar").classList.toggle("oculto", !tentar);
  $("guia-voltar-aviso").classList.toggle("oculto", !voltar);
}
const FALHA = (e) => { const x = new Error(e); x.falha = true; return x; };

/* ------------------------------------------------------------ abrir o guia */
async function baixarArquivo() {
  let r;
  try { r = await fetch(`${ARQUIVO.href}?nc=${Date.now()}`, { cache: "no-store" }); }
  catch (e) { throw FALHA("sem comunicação ao baixar guia.dados"); }
  if (r.status === 404) { const x = new Error("guia.dados ainda não publicado"); x.naoPublicado = true; throw x; }
  if (!r.ok) throw FALHA(`guia.dados HTTP ${r.status}`);
  return new Uint8Array(await r.arrayBuffer());
}

async function buscarChave(versao) {
  const token = await tokenServidor();
  if (!token) { const x = new Error("sem-login"); x.semLogin = true; throw x; }
  let r;
  try {
    r = await fetch(`${SB_URL}/rest/v1/${TABELA_CHAVE}?select=chave_b64&versao=eq.${versao}&ativa=eq.true&limit=1`, {
      headers: { apikey: SB_KEY, Authorization: `Bearer ${token}` },
    });
  } catch { throw FALHA("sem comunicação ao buscar a chave"); }
  if (r.status === 401 || r.status === 403) { const x = new Error("chave negada"); x.negado = true; throw x; }
  if (!r.ok) throw FALHA(`chave HTTP ${r.status}`);
  const linhas = await r.json().catch(() => []);
  if (!Array.isArray(linhas) || !linhas[0]?.chave_b64) { const x = new Error("chave indisponível"); x.negado = true; throw x; }
  return Uint8Array.from(atob(linhas[0].chave_b64), (c) => c.charCodeAt(0));
}

async function descriptografar(dados) {
  if (dados.length < 5 + 12 + 16 || !MAGIA.every((b, i) => dados[i] === b)) { const x = new Error("guia.dados com formato inválido"); x.invalido = true; throw x; }
  const versao = dados[4];
  const chaveBruta = await buscarChave(versao);
  let claro;
  try {
    const chave = await crypto.subtle.importKey("raw", chaveBruta, { name: "AES-GCM" }, false, ["decrypt"]);
    claro = await crypto.subtle.decrypt({ name: "AES-GCM", iv: dados.slice(5, 17), additionalData: dados.slice(0, 5) },
      chave, dados.slice(17));
  } catch (e) { const x = new Error("falha ao descriptografar: arquivo alterado ou chave diferente"); x.invalido = true; throw x; }
  if (typeof DecompressionStream !== "function") { const x = new Error("sem DecompressionStream"); x.navegador = true; throw x; }
  try {
    const fluxo = new Blob([claro]).stream().pipeThrough(new DecompressionStream("gzip"));
    return await new Response(fluxo).text();
  } catch (e) { const x = new Error("falha ao descompactar"); x.invalido = true; throw x; }
}

function mostrar(html) {
  // o guia segue o tema do NOCTUS: as regras de visual dele só valem com este atributo em <html>
  const claro = document.documentElement.dataset.tema === "claro";
  const pronto = html.replace(/<html\b/i, `<html data-noctus="${claro ? "claro" : "escuro"}"`);
  const q = $("guia-quadro");
  q.srcdoc = pronto;
  $("guia-aviso").classList.add("oculto");
  q.classList.remove("oculto");
}

async function abrir() {
  aviso("Abrindo o guia…", "Confirmando seu acesso.", { voltar: false });
  if (sessaoGravada()?.precisaEmail) { location.replace("../conta/#email"); return; }
  if (!ehAdminNoNavegador()) {
    aviso("Guia indisponível", "Este guia está disponível só para administradores do módulo.");
    return;
  }
  const confirmado = await adminConfirmado();
  if (confirmado === "nao") { aviso("Guia indisponível", "Este guia está disponível só para administradores do módulo."); return; }
  if (confirmado === "falha") {
    registrarErro(new Error("confirmação do usuário sem resposta"), "abertura do guia do Controle Bancário");
    aviso("Não consegui abrir o guia", "Falha de comunicação com o servidor. Tente novamente em instantes; se o problema continuar, contate o administrador.", { tentar: true });
    return;
  }
  try {
    const dados = await baixarArquivo();
    mostrar(await descriptografar(dados));
  } catch (e) {
    if (e.naoPublicado) {
      aviso("O guia ainda não está disponível", "O arquivo do guia ainda não foi publicado. Avise o administrador do NOCTUS.");
    } else if (e.semLogin) {
      aviso("Sua sessão expirou", "Entre de novo no NOCTUS e abra o guia outra vez.");
    } else if (e.negado) {
      aviso("Guia indisponível", "Seu acesso ao guia não foi liberado. Se isso for um engano, contate o administrador.");
    } else if (e.navegador) {
      aviso("Navegador não compatível", "Este navegador é antigo demais para abrir o guia. Atualize o navegador e tente de novo.");
    } else if (e.invalido) {
      registrarErro(e, "abertura do guia do Controle Bancário");
      aviso("Não consegui abrir o guia", "O arquivo do guia está inválido ou foi alterado. Contate o administrador.");
    } else {
      registrarErro(e, "abertura do guia do Controle Bancário");
      aviso("Não consegui abrir o guia", "Falha de comunicação com o servidor. Tente novamente em instantes; se o problema continuar, contate o administrador.", { tentar: true });
    }
  }
}

$("guia-tentar").addEventListener("click", () => { abrir().catch((e) => { registrarErro(e, "abertura do guia do Controle Bancário"); }); });
abrir().catch((e) => {
  registrarErro(e, "abertura do guia do Controle Bancário");
  aviso("Não consegui abrir o guia", "Ocorreu uma falha inesperada. Tente novamente; se o problema continuar, contate o administrador.", { tentar: true });
});
