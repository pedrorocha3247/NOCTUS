/**
 * Configurações > Usuários (29/12/2026, pedido do Rocha): todos os cadastrados e, ao clicar em um, os módulos que ele vê,
 * o perfil e a exclusão. Só o administrador principal: a tela confere o dono do token e a função noctus-admin-usuarios
 * confere de novo antes de gravar. Os módulos valem também no banco (noctus_tem_modulo), não só na tela.
 * O e-mail não é mostrado: nos cadastros antigos ele foi gerado pelo sistema e não serve para identificar a pessoa.
 */
import { MODULOS } from "../modulos.js";

const LOGIN = "Saia e entre de novo no NOCTUS e tente outra vez.";
const chave = (t) => String(t ?? "").trim().toLowerCase();
const mesmos = (a, b) => a.length === b.length && a.every((x) => b.includes(x));

/** ctx: { url, apikey, pegarToken, ehPrincipalNoServidor, esc, msgErro, usuarioPrincipal } */
export function telaDeUsuarios(caixa, ctx) {
  const { esc } = ctx;
  let lista = [], aberto = null, confirmando = null, ocupado = false, aviso = null, avisoGeral = null;
  const rascunho = {};   // escolhas ainda não salvas, por usuário: trocar de pessoa não perde o que foi marcado

  const ehPrincipal = (u) => chave(u.username) === ctx.usuarioPrincipal;
  const ehAdm = (u) => Array.isArray(u.roles) && u.roles.includes("admin");
  const salvos = (u) => MODULOS.map((m) => m.id).filter((id) => (u.modulos || []).includes(id));
  const marcados = (u) => rascunho[u.username] || salvos(u);
  const mudou = (u) => !mesmos(marcados(u), salvos(u));
  const nomeDe = (u) => u.display_name || u.username;

  async function buscar() {
    if (!(await ctx.ehPrincipalNoServidor())) {
      throw Object.assign(new Error("administrador não confirmado"), { texto: `Não consegui confirmar o administrador no servidor. ${LOGIN}` });
    }
    const r = await fetch(`${ctx.url}/rest/v1/usuarios_noctus?select=username,display_name,roles,created_at,modulos&order=created_at.asc`,
      { cache: "no-store", headers: { apikey: ctx.apikey, Authorization: `Bearer ${await ctx.pegarToken()}` } });
    if (!r.ok) throw new Error(`HTTP ${r.status}`);
    const l = await r.json();
    if (!Array.isArray(l)) throw new Error("resposta inesperada");
    // quem está sem módulo aparece primeiro: é quem espera liberação
    return l.map((u, i) => [u, i]).sort(([a, i], [b, j]) =>
      (salvos(a).length || ehPrincipal(a) ? 1 : 0) - (salvos(b).length || ehPrincipal(b) ? 1 : 0) || i - j).map(([u]) => u);
  }
  const semModulos = (l = lista) => l.filter((u) => !ehPrincipal(u) && !salvos(u).length).length;

  /** Grava no servidor. Devolve { ok, dados } ou { erro: "texto para a tela" }. */
  async function pedir(corpo, falha) {
    try {
      const token = await ctx.pegarToken();
      if (!token) return { erro: `${falha}: sua sessão expirou. ${LOGIN}` };
      const r = await fetch(`${ctx.url}/functions/v1/noctus-admin-usuarios`, { method: "POST",
        headers: { apikey: ctx.apikey, Authorization: `Bearer ${token}`, "Content-Type": "application/json" }, body: JSON.stringify(corpo) });
      const dados = await r.json().catch(() => ({}));
      if (r.ok && dados.ok) return { ok: true, dados };
      if (dados.error) return { erro: `${falha}. ${dados.error}` };
      throw new Error(`HTTP ${r.status}`);
    } catch (e) { return { erro: ctx.msgErro(e, falha) }; }
  }

  /* ------------------------------------------------------------ desenho */
  const quadroAviso = (a) => (a ? `<div class="alerta usuarios__aviso ${a.erro ? "erro" : "ok"}" role="${a.erro ? "alert" : "status"}">${esc(a.texto)}
    <button type="button" class="alerta__x" data-u="fechar-aviso" title="Dispensar" aria-label="Dispensar mensagem">✕</button></div>` : "");

  function painel(u) {
    const nome = esc(nomeDe(u)), sel = marcados(u), adm = ehAdm(u), trava = ocupado ? "disabled" : "";
    if (ehPrincipal(u)) return `<p class="sub">Administrador principal: vê todos os módulos e não pode ser alterado.</p>`;
    const opcoes = MODULOS.map((m) => `<label class="usr-mod">
        <span class="cfg-linha__texto"><strong>${esc(m.nome)}</strong><span class="sub">${esc(m.resumo)}</span></span>
        <span class="interruptor"><input type="checkbox" role="switch" data-modulo="${m.id}" ${sel.includes(m.id) ? "checked" : ""} ${trava}>
          <span class="interruptor__trilho" aria-hidden="true"><span class="interruptor__bola"></span></span></span></label>`).join("");
    const todos = sel.length === MODULOS.length, novo = adm ? "Usuário" : "Administrador";
    const confirma = (pergunta, acao, classe) => `<div class="usr-confirma" role="group" aria-label="Confirmação"><span>${pergunta}</span>
        <button type="button" class="botao ${classe} pequeno" data-u="${acao}" ${trava}>${ocupado ? "Aguarde..." : "Confirmar"}</button>
        <button type="button" class="botao fantasma pequeno" data-u="cancelar" ${trava}>Cancelar</button></div>`;
    let conta;
    if (confirmando === "perfil") conta = confirma(`Tornar ${nome} ${novo}?${adm ? "" : " Administrador altera o OTN e os valores de Remessas e abre o guia do Controle Bancário."}`, "confirmar-perfil", "primario");
    else if (confirmando === "excluir") conta = confirma(`Excluir ${nome}? A conta, as conferências e os anexos dessa pessoa são apagados e não há como desfazer.`, "confirmar-excluir", "perigo");
    else conta = `<span class="sub">Perfil: <b>${adm ? "Administrador" : "Usuário"}</b></span>
        <span class="usr-conta__acoes"><button type="button" class="botao fantasma pequeno" data-u="perfil" ${trava}>Tornar ${novo}</button>
        ${adm ? "" : `<button type="button" class="botao fantasma pequeno usuarios__excluir" data-u="excluir" ${trava}>Excluir usuário</button>`}</span>`;
    return `<div class="usr-mods" role="group" aria-label="Módulos de ${nome}">${opcoes}</div>
      <div class="usr-acoes">
        <button type="button" class="botao primario" data-u="salvar" ${ocupado || !mudou(u) ? "disabled" : ""}>${ocupado && !confirmando ? "Salvando..." : "Salvar módulos"}</button>
        <button type="button" class="botao fantasma" data-u="todos" ${trava}>${todos ? "Desmarcar todos" : "Marcar todos"}</button>
        ${mudou(u) ? `<button type="button" class="botao fantasma" data-u="desfazer" ${trava}>Desfazer</button>` : ""}
      </div>
      ${quadroAviso(aviso)}
      <div class="usr-conta">${conta}</div>`;
  }

  function desenhar(foco) {
    const linhas = lista.map((u, i) => {
      const n = salvos(u).length, principal = ehPrincipal(u), abre = aberto === u.username, nome = nomeDe(u);
      const iniciais = (nome.match(/[\p{L}\d]+/gu) || []).map((p) => p[0]).slice(0, 2).join("").toUpperCase();
      const data = u.created_at ? new Date(u.created_at).toLocaleDateString("pt-BR") : "";
      const qtd = principal || n === MODULOS.length ? "Todos os módulos" : n ? `${n} de ${MODULOS.length} módulos` : "Sem módulos";
      return `<li class="usr${abre ? " usr--aberto" : ""}">
        <button type="button" class="usr__linha" data-i="${i}" aria-expanded="${abre}" aria-controls="usr-painel-${i}">
          <span class="usr__ini" aria-hidden="true">${esc(iniciais)}</span>
          <span class="usr__quem"><strong>${esc(nome)}</strong><span class="sub">${ehAdm(u) ? "Administrador" : "Usuário"}${data ? ` · desde ${esc(data)}` : ""}</span></span>
          ${!abre && mudou(u) ? `<span class="usr__tag usr__tag--aviso">Não salvo</span>` : ""}
          <span class="usr__tag ${n || principal ? "" : "usr__tag--aviso"}">${qtd}</span>
          <svg class="usr__seta" viewBox="0 0 16 16" width="16" height="16" aria-hidden="true"><path d="M4 6l4 4 4-4" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>
        </button>
        <div class="usr__painel" id="usr-painel-${i}" ${abre ? "" : "hidden"}>${abre ? painel(u) : ""}</div></li>`;
    }).join("");
    caixa.innerHTML = `${quadroAviso(avisoGeral)}<ul class="usr-lista">${linhas}</ul>`;
    if (foco) caixa.querySelector(foco)?.focus({ preventScroll: true });
  }

  /* ------------------------------------------------------------ ações */
  const atual = () => lista.find((u) => u.username === aberto);
  async function gravar(corpo, falha, aoGravar) {
    const u = atual();
    ocupado = true; aviso = null; desenhar();
    const r = await pedir({ ...corpo, username: u.username }, falha);
    ocupado = false; confirmando = null;
    if (r.ok) aoGravar(u, r.dados); else aviso = { erro: true, texto: r.erro };
    desenhar();
  }
  const ACOES = {
    "fechar-aviso": () => { aviso = avisoGeral = null; },
    todos: (u) => { rascunho[u.username] = marcados(u).length === MODULOS.length ? [] : MODULOS.map((m) => m.id); aviso = null; },
    desfazer: (u) => { delete rascunho[u.username]; aviso = null; },
    perfil: () => { confirmando = "perfil"; aviso = null; },
    excluir: () => { confirmando = "excluir"; aviso = null; },
    cancelar: () => { confirmando = null; },
    salvar: (u) => gravar({ acao: "modulos", modulos: marcados(u) }, "Não consegui salvar os módulos", (x, d) => {
      x.modulos = d.modulos; delete rascunho[x.username];
      aviso = { texto: d.modulos.length ? `Módulos de ${nomeDe(x)} salvos. Se a pessoa estiver com o NOCTUS aberto, basta recarregar a página.`
        : `${nomeDe(x)} ficou sem módulos. O que a pessoa já fez continua guardado.` };
    }),
    "confirmar-perfil": (u) => gravar({ acao: "perfil", perfil: ehAdm(u) ? "user" : "admin" }, "Não consegui alterar o perfil", (x, d) => {
      x.roles = d.roles; aviso = { texto: `Perfil alterado para ${ehAdm(x) ? "Administrador" : "Usuário"}. Vale a partir do próximo login dessa pessoa. Os módulos não mudaram.` };
    }),
    "confirmar-excluir": () => gravar({ acao: "excluir" }, "Não consegui excluir", (x, d) => {
      const n = d.anexosRemovidos || 0;
      lista = lista.filter((y) => y !== x); delete rascunho[x.username]; aberto = null;
      avisoGeral = { texto: `${nomeDe(x)} foi excluído${n ? `, com ${n} ${n === 1 ? "anexo" : "anexos"}` : ""}.` };
    }),
  };
  caixa.addEventListener("click", (ev) => {
    const linha = ev.target.closest(".usr__linha"), b = ev.target.closest("[data-u]");
    if (ocupado) return;
    if (linha) {
      const u = lista[Number(linha.dataset.i)];
      aberto = aberto === u.username ? null : u.username;
      confirmando = null; aviso = null; avisoGeral = null;
      return desenhar(`.usr__linha[data-i="${linha.dataset.i}"]`);
    }
    if (!b) return;
    const acao = b.dataset.u, r = ACOES[acao]?.(atual());
    if (!(r instanceof Promise)) desenhar(acao === "perfil" || acao === "excluir" ? '[data-u="cancelar"]' : acao === "cancelar" ? '[data-u="perfil"]' : `[data-u="${acao}"]`);
  });
  caixa.addEventListener("change", (ev) => {
    const id = ev.target.dataset?.modulo, u = atual();
    if (!id || !u || ocupado) return;
    const s = new Set(marcados(u));
    if (ev.target.checked) s.add(id); else s.delete(id);
    rascunho[u.username] = MODULOS.map((m) => m.id).filter((x) => s.has(x));
    aviso = null;
    desenhar(`[data-modulo="${id}"]`);
  });

  return {
    /** Busca a lista no servidor. Escolha marcada e não salva continua lá, sinalizada como "Não salvo". */
    async abrir() {
      caixa.innerHTML = `<p class="sub" role="status">Carregando usuários...</p>`;
      aberto = confirmando = aviso = avisoGeral = null;
      try { lista = await buscar(); desenhar(); } catch (e) {
        caixa.innerHTML = `<div class="alerta erro usuarios__aviso" role="alert">${esc(e?.texto || ctx.msgErro(e, "Não consegui carregar os usuários"))}
          <button type="button" class="alerta__x" data-u="fechar-aviso" title="Dispensar" aria-label="Dispensar mensagem">✕</button></div>`;
        caixa.querySelector(".alerta__x").onclick = (ev) => { ev.stopPropagation(); ev.target.closest(".alerta").remove(); };
      }
    },
    /** Para a linha "Usuários" das Configurações: { total, sem } ou null se o servidor não respondeu. */
    async contar() { try { const l = await buscar(); return { total: l.length, sem: semModulos(l) }; } catch { return null; } },
  };
}
