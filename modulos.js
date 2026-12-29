/**
 * NOCTUS: quais módulos o usuário vê (29/12/2026, pedido do Rocha).
 * Quem decide é o SERVIDOR (noctus_meus_modulos): a tela só mostra ou esconde, e as regras das tabelas usam a mesma lista,
 * então editar o navegador não dá acesso a dado nenhum. A última resposta fica guardada só para a tela não piscar e para
 * quem já tem o módulo não parar quando o servidor não responde.
 * O painel (app.js) tem uma cópia desta consulta. Os códigos são os mesmos da coluna usuarios_noctus.modulos.
 */
const SB_URL = "https://wyyqjlwzphlhnplmirlg.supabase.co";
const SB_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Ind5eXFqbHd6cGhsaG5wbG1pcmxnIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODQyMTU0MDcsImV4cCI6MjA5OTc5MTQwN30.8TEY_BZAm7P9vwuU0Eh5jzw6rgzcPOpTXk_gBU5FQJc";
const CHAVE = "noctus.modulos";

export const MODULOS = [
  { id: "conferencia", nome: "Conferência de Pagamentos", resumo: "Relatório de débito, pareceres e planilha." },
  { id: "controle-bancario", nome: "Controle Bancário", resumo: "Fluxo do dia, saldos e transferências." },
  { id: "conciliacoes", nome: "Conciliações Bancárias", resumo: "Extrato contra o sistema." },
  { id: "remessas", nome: "Remessas", resumo: "Validação e comparação de remessas." },
  { id: "conversao-arquivos", nome: "Conversão de Arquivos", resumo: "Telegramas dos Correios e conciliação." },
];

const usuario = () => {
  try { return String(JSON.parse(localStorage.getItem("sipep.session")).user.username || "").trim().toLowerCase(); } catch { return ""; }
};
/** Última lista confirmada pelo servidor para ESTE usuário neste navegador; null se não houver. */
export function modulosGuardados() {
  try {
    const g = JSON.parse(localStorage.getItem(CHAVE));
    return g && usuario() && g.u === usuario() && Array.isArray(g.m) ? g.m : null;
  } catch { return null; }
}

/**
 * "sim", "nao", "sem-login" ou "falha" (o servidor não respondeu e não há resposta anterior).
 * pegarToken: a função do próprio módulo que devolve o token da sessão, renovando se preciso.
 */
export async function situacaoModulo(id, pegarToken) {
  const de = (m) => (m.includes(id) ? "sim" : "nao");
  let token = null;
  try { token = await pegarToken(); } catch { /* tratado abaixo */ }
  const antes = modulosGuardados();
  if (token) {
    for (const espera of [0, 1500]) {
      if (espera) await new Promise((r) => setTimeout(r, espera));
      try {
        const r = await fetch(`${SB_URL}/rest/v1/rpc/noctus_meus_modulos`, { method: "POST", cache: "no-store", signal: AbortSignal.timeout?.(8000),
          headers: { apikey: SB_KEY, Authorization: `Bearer ${token}`, "Content-Type": "application/json" }, body: "{}" });
        if (r.status === 401 || r.status === 403) return "sem-login";
        if (!r.ok) continue;
        const m = await r.json();
        if (!Array.isArray(m)) continue;
        try { localStorage.setItem(CHAVE, JSON.stringify({ u: usuario(), m })); } catch { /* sem espaço: segue sem guardar */ }
        return de(m);
      } catch { /* sem comunicação: tenta mais uma vez */ }
    }
  }
  if (antes) return de(antes);
  return token ? "falha" : "sem-login";
}

const TELAS = {
  nao: ["Módulo não liberado", "Este módulo ainda não está liberado para o seu usuário. Peça a liberação ao administrador.", "Voltar ao painel"],
  "sem-login": ["Entre no NOCTUS", "Sua sessão terminou. Entre de novo para usar este módulo.", "Ir para a entrada"],
  falha: ["Não consegui abrir o módulo", "O servidor não respondeu agora. Confira a internet e recarregue a página em alguns instantes.", "Voltar ao painel"],
};
/** Troca o conteúdo da página pelo quadro explicando por que o módulo não abriu. */
export function telaSemModulo(situacao) {
  const [titulo, texto, botao] = TELAS[situacao] || TELAS.falha;
  if (!document.getElementById("sem-modulo-css")) {
    const s = document.createElement("style");
    s.id = "sem-modulo-css";
    s.textContent = `body.sem-modulo main:not(#sem-modulo){display:none!important}
#sem-modulo{display:flex;align-items:center;justify-content:center;min-height:62vh;padding:2rem 1rem;max-width:none}
#sem-modulo section{width:100%;max-width:460px;text-align:center;background:var(--color-surface);border:1px solid var(--color-border);border-radius:var(--radius-lg,16px);padding:2.25rem 1.5rem}
#sem-modulo .ico{width:60px;height:60px;margin:0 auto 1.1rem;border-radius:18px;display:flex;align-items:center;justify-content:center;color:var(--color-green);background:var(--color-green-dim)}
#sem-modulo h2{margin:0 0 .5rem;font-size:1.25rem}
#sem-modulo p{margin:0 auto 1.5rem;max-width:340px;color:var(--color-text-secondary)}
#sem-modulo a{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:0 1.1rem;border:1px solid var(--color-border);border-radius:var(--radius-md,10px);color:var(--color-text);font-weight:600;text-decoration:none}
#sem-modulo a:hover{border-color:var(--color-text-muted)}`;
    document.head.append(s);
  }
  document.getElementById("sem-modulo")?.remove();
  const m = document.createElement("main");
  m.id = "sem-modulo";
  // textos fixos deste arquivo: nada aqui vem do usuário
  m.innerHTML = `<section role="status"><div class="ico" aria-hidden="true"><svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="4.5" y="10.5" width="15" height="10" rx="2.2"/><path d="M8 10.5V7a4 4 0 0 1 8 0v3.5"/></svg></div>
    <h2>${titulo}</h2><p>${texto}</p><a href="../#/">${botao}</a></section>`;
  document.body.classList.add("sem-modulo");
  (document.querySelector("header") || document.body.firstElementChild).after(m);
}
