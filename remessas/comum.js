/**
 * Remessas e Conversão de Arquivos — peças de tela usadas pelos dois módulos: mensagens, sessão (a mesma do painel),
 * servidor, área de soltar arquivos e download.
 */
import { situacaoModulo, telaSemModulo } from "../modulos.js";

const SB_URL = "https://wyyqjlwzphlhnplmirlg.supabase.co";
const SB_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Ind5eXFqbHd6cGhsaG5wbG1pcmxnIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODQyMTU0MDcsImV4cCI6MjA5OTc5MTQwN30.8TEY_BZAm7P9vwuU0Eh5jzw6rgzcPOpTXk_gBU5FQJc";
const CHAVE_SESSAO = "sipep.session";
const MSG_FALHA = "Não consegui falar com o servidor agora. Confira a internet e tente de novo em alguns instantes.";

export const $ = (id) => document.getElementById(id);
export const esc = (t) => String(t ?? "").replace(/[&<>"']/g, (c) =>
  ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
export const moeda = (v) => Number(v || 0).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
export const inteiro = (v) => Number(v || 0).toLocaleString("pt-BR");
export const plural = (n, um, varios) => `${inteiro(n)} ${n === 1 ? um : varios}`;

/* ------------------------------------------------------------ mensagens */
/** Aviso legível passa para a tela; falha técnica vira texto simples e vai ao registro de erros. */
export function msgErro(e, oQueFalhou, padrao = MSG_FALHA) {
  if (e?.aviso) return e.message;
  if (e?.message === "sem-login") return `${oQueFalhou}: sua sessão expirou. Entre de novo no NOCTUS e repita a operação.`;
  try { window.NoctusErros?.registrar(e, oQueFalhou); } catch { /* sem registro, segue */ }
  if (/^HTTP 4/.test(e?.message)) return `${oQueFalhou}. O servidor recusou o pedido e nada foi gravado. Se acontecer de novo, avise o Rocha.`;   // não é internet
  return `${oQueFalhou}. ${padrao}`;
}
const ICONE_X = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" ' +
  'stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>';
/** Toda mensagem leva o × para removê-la. `html` já vem escapado por quem chama. */
export const alerta = (tipo, html) => `<div class="alerta ${tipo}" role="${tipo === "erro" ? "alert" : "status"}">` +
  `<div class="alerta__texto">${html}</div>` +
  `<button type="button" class="alerta__x" aria-label="Remover mensagem" title="Remover mensagem">${ICONE_X}</button></div>`;
document.addEventListener("click", (e) => e.target.closest?.(".alerta__x")?.closest(".alerta")?.remove());

/* ------------------------------------------------------------ sessão e servidor */
export function sessaoGravada() {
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
      method: "POST", headers: { apikey: SB_KEY, "Content-Type": "application/json" },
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
/** Identificador do login (uuid) que vem no token. O "id" guardado no perfil do navegador NÃO serve: é "1" ou o nome de usuário. */
export function idDoLogin() {
  try {
    const p = sessaoGravada().accessToken.split(".")[1].replace(/-/g, "+").replace(/_/g, "/");
    const { sub } = JSON.parse(atob(p));
    return /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(sub) ? sub : null;
  } catch { return null; }
}
export async function servidor(caminho, opcoes = {}, tentouRenovar = false) {
  const token = (sessaoAtual() || (await renovarSessao()))?.accessToken;
  if (!token) throw new Error("sem-login");
  const r = await fetch(`${SB_URL}/rest/v1/${caminho}`, { cache: "no-store", ...opcoes,
    headers: { apikey: SB_KEY, Authorization: `Bearer ${token}`, "Content-Type": "application/json", ...(opcoes.headers || {}) } });
  if (r.status === 401 && !tentouRenovar) {
    if (await renovarSessao()) return servidor(caminho, opcoes, true);
    throw new Error("sem-login");
  }
  if (!r.ok) throw new Error(`HTTP ${r.status} em ${caminho.split("?")[0]}`);
  return r;
}
/** Quem decide é o servidor (mesma regra do resto do NOCTUS). */
export async function ehAdministrador() {
  if (!sessaoGravada()?.user?.roles?.includes?.("admin")) return false;
  try { return (await (await servidor("rpc/noctus_eh_admin", { method: "POST", body: "{}" })).json()) === true; } catch { return false; }
}

/* ------------------------------------------------------------ arquivos */
const carregados = new Map();
/** Biblioteca de planilha ou de .zip: só é baixada quando for usada. */
export function biblioteca(global, caminho) {
  if (window[global]) return Promise.resolve(window[global]);
  if (!carregados.has(global)) carregados.set(global, new Promise((ok, falha) => {
    const s = document.createElement("script");
    s.src = caminho;
    s.onload = () => (window[global] ? ok(window[global]) : falha(new Error(`${global} não carregou`)));
    s.onerror = () => { carregados.delete(global); s.remove(); falha(new Error(`${global} não carregou`)); };
    document.head.append(s);
  }));
  return carregados.get(global);
}
export const libExcelJS = () => biblioteca("ExcelJS", "../remessas/vendor/exceljs.min.js");
export const libJSZip = () => biblioteca("JSZip", "../remessas/vendor/jszip.min.js");
export const libXLSX = () => biblioteca("XLSX", "../conferencia/vendor/xlsx.full.min.js");

export function baixar({ nome, bytes, tipo }) {
  const url = URL.createObjectURL(new Blob([bytes], { type: tipo }));
  const a = document.createElement("a");
  a.href = url; a.download = nome;
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

/** Caminho/arquivo de tudo que foi solto, abrindo pastas. */
async function lerSolto(dt) {
  const entradas = [...(dt.items || [])].map((i) => i.webkitGetAsEntry?.()).filter(Boolean);
  if (!entradas.some((e) => e.isDirectory)) return [...dt.files].map((f) => ({ arquivo: f, rel: f.name }));
  const saida = [];
  const andar = async (e, base) => {
    if (e.isFile) { const f = await new Promise((ok, no) => e.file(ok, no)); saida.push({ arquivo: f, rel: base + f.name }); return; }
    const leitor = e.createReader();
    for (;;) {
      const lote = await new Promise((ok, no) => leitor.readEntries(ok, no));   // vem de 100 em 100
      if (!lote.length) break;
      for (const x of lote) await andar(x, `${base}${e.name}/`);
    }
  };
  for (const e of entradas) await andar(e, "");
  return saida;
}
/** Área "clique ou arraste". aoReceber([{ arquivo, rel }], viaPasta) */
export function ligarSolta(solta, entrada, aoReceber) {
  solta.addEventListener("click", (e) => { if (!e.target.closest("button")) entrada.click(); });
  solta.addEventListener("keydown", (e) => {
    if (e.target === solta && (e.key === "Enter" || e.key === " ")) { e.preventDefault(); entrada.click(); }
  });
  for (const ev of ["dragenter", "dragover"]) solta.addEventListener(ev, (e) => { e.preventDefault(); solta.classList.add("ativa"); });
  for (const ev of ["dragleave", "drop"]) solta.addEventListener(ev, (e) => {
    e.preventDefault();
    if (ev === "dragleave" && e.relatedTarget && solta.contains(e.relatedTarget)) return;
    solta.classList.remove("ativa");
  });
  solta.addEventListener("drop", async (e) => {
    try { const l = await lerSolto(e.dataTransfer); if (l.length) aoReceber(l); } catch { /* o navegador recusou a pasta */ }
  });
  entrada.addEventListener("change", () => {
    const l = [...entrada.files].map((f) => ({ arquivo: f, rel: f.webkitRelativePath || f.name }));
    entrada.value = "";
    if (l.length) aoReceber(l);
  });
}
// arquivo solto fora da área não pode abrir no lugar da página
for (const ev of ["dragover", "drop"]) window.addEventListener(ev, (e) => e.preventDefault());

/* ------------------------------------------------------------ abas */
/** Botões role="tab" com aria-controls; setas do teclado e a aba no endereço (#comparacao). */
export function ligarAbas(lista, aoAbrir = () => {}) {
  const abas = [...lista.querySelectorAll('[role="tab"]')];
  const abrir = (b, foco) => {
    for (const x of abas) {
      const s = x === b;
      x.setAttribute("aria-selected", String(s)); x.tabIndex = s ? 0 : -1;
      $(x.getAttribute("aria-controls")).hidden = !s;
    }
    if (foco) b.focus();
    try { history.replaceState(null, "", `#${b.dataset.aba}`); } catch { /* sem endereço, segue */ }
    aoAbrir(b.dataset.aba);
  };
  lista.addEventListener("click", (e) => { const b = e.target.closest('[role="tab"]'); if (b) abrir(b); });
  lista.addEventListener("keydown", (e) => {
    const i = abas.indexOf(document.activeElement), n = abas.length;
    const j = { ArrowRight: i + 1, ArrowLeft: i - 1 + n, Home: 0, End: n - 1 }[e.key];
    if (i >= 0 && j !== undefined) { e.preventDefault(); abrir(abas[j % n], true); }
  });
  abrir(abas.find((b) => `#${b.dataset.aba}` === location.hash) || abas[0]);
}

/** Só abre para quem tem o módulo liberado (29/12/2026). id: código do módulo em modulos.js. */
export async function abrirModulo(id, ligar) {
  const situacao = await situacaoModulo(id, async () => (sessaoAtual() || (await renovarSessao()))?.accessToken || null);
  if (situacao !== "sim") { telaSemModulo(situacao); return; }
  $("modulo").classList.remove("oculto");
  await ligar();
}
