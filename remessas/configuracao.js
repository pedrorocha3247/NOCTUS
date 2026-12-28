/**
 * Remessas — valores usados na validação (tela Configurações, aberta pela engrenagem do topo).
 *
 * Ficam no servidor, na tabela config_noctus (chave "remessas_validacao"): todo usuário lê, só administrador altera (regra do
 * banco). O repositório é público, então os valores não são escritos aqui. Sem conseguir ler, o módulo NÃO valida: o sistema
 * original usava uma tabela antiga nesse caso e apontava divergência errada sem avisar.
 */
import { $, esc, alerta, msgErro, servidor, sessaoGravada, idDoLogin, ehAdministrador } from "./comum.js";
import { lerConfiguracao, alteracoes } from "./regras.js";

const CHAVE = "remessas_validacao", MAX_HISTORICO = 50;
let atual = null;       // { cfg, historico, versao }
let admin = false;

class Aviso extends Error { constructor(m) { super(m); this.aviso = true; } }

/** Lê do servidor. Chamado antes de cada validação, para usar sempre o valor em vigor. */
export async function buscarConfiguracao() {
  const [l] = await (await servidor(`config_noctus?select=valor,atualizado_em&chave=eq.${CHAVE}`)).json();
  // o banco devolve vazio para quem ainda não foi liberado (28/12/2026)
  if (!l) throw new Aviso("Seu usuário ainda não foi liberado para ver os cadastros da empresa. Peça a liberação ao Rocha.");
  const cfg = lerConfiguracao(l?.valor);
  if (!cfg) throw new Aviso("Os valores de Configurações não estão completos no servidor. Nada foi processado. Avise o Rocha.");
  atual = { cfg, historico: Array.isArray(l.valor.historico) ? l.valor.historico : [], versao: l.atualizado_em };
  return cfg;
}

const campo = (chave, i, v, rotulo) => `<input type="number" step="0.01" min="0" inputmode="decimal" class="campo" data-k="${esc(chave)}" data-i="${i}" ` +
  `aria-label="${esc(rotulo)}" value="${v == null ? "" : Number(v).toFixed(2)}" placeholder="—"${admin ? "" : " readonly"}>`;

function desenhar() {
  const { EMP_MAP, BASE_FIXOS } = atual.cfg;
  const quadro = (titulo, texto, colunas, linhas) => `<h2 class="rotulo">${titulo}</h2><section class="quadro"><p class="quadro__texto">${texto}</p>` +
    `<div class="quadro__tabela"><table class="tabela"><thead><tr>${colunas.map((c, i) => `<th scope="col"${i ? ' class="num"' : ""}>${c}</th>`).join("")}</tr></thead><tbody>${linhas.join("")}</tbody></table></div></section>`;
  $("cfg-corpo").innerHTML =
    quadro("Valores por empreendimento", "Melhoramentos e Fundo de Transporte aplicados por empreendimento no modo Boleto.",
      ["Empreendimento", "Melhoramentos (R$)", "Fundo de Transporte (R$)"],
      Object.entries(EMP_MAP).map(([e, v]) => `<tr><td><strong>${esc(e)}</strong></td><td class="num">${campo(`E|${e}`, "Melhoramentos", v.Melhoramentos, `${e}, Melhoramentos`)}</td>` +
        `<td class="num">${campo(`E|${e}`, "Fundo de Transporte", v["Fundo de Transporte"], `${e}, Fundo de Transporte`)}</td></tr>`)) +
    quadro("Encargos fixos base", "Aplicados a todos os empreendimentos nos modos Boleto e Débito/Crédito. O 2º valor é opcional: preencha só quando o encargo aceita dois valores distintos.",
      ["Encargo", "1º valor (R$)", "2º valor (R$)"],
      Object.entries(BASE_FIXOS).map(([n, v]) => `<tr><td>${esc(n)}</td><td class="num">${campo(`F|${n}`, 0, v[0], `${n}, 1º valor`)}</td><td class="num">${campo(`F|${n}`, 1, v[1], `${n}, 2º valor`)}</td></tr>`)) +
    (admin ? "" : `<p class="sub">Só administradores alteram estes valores.</p>`);
  $("cfg-acoes").hidden = !admin;
  const h = atual.historico;
  $("cfg-historico").hidden = false;
  $("cfg-hist-corpo").innerHTML = `<table class="tabela">` + (h.length ? `<thead><tr><th scope="col">Data</th><th scope="col">Quem</th><th scope="col">Campo</th><th scope="col" class="num">Antes</th><th scope="col" class="num">Depois</th></tr></thead><tbody>` +
    h.flatMap((e) => e.alteracoes.map((a, i) => `<tr><td class="nowrap">${i ? "" : esc(e.data)}</td><td>${i ? "" : esc(e.por || "")}</td><td>${esc(a.campo.replace(" — ", ": "))}</td>` +
      `<td class="num">${esc(a.antes.replaceAll(".", ","))}</td><td class="num">${esc(a.depois.replaceAll(".", ","))}</td></tr>`)).join("") + "</tbody>"
    : `<tbody><tr><td class="vazia">Nenhuma alteração registrada.</td></tr></tbody>`) + "</table>";
  conferirCampos();
}

const campos = () => [...$("cfg-corpo").querySelectorAll("input")];
function conferirCampos() {
  let mudou = false, invalido = false;
  for (const c of campos()) {
    const opcional = c.dataset.i === "1", ruim = c.validity.badInput || (c.value === "" ? !opcional : !(Number(c.value) > 0) || !c.checkValidity());
    const m = c.value !== c.defaultValue && Number(c.value || 0) !== Number(c.defaultValue || 0) || ruim;
    c.classList.toggle("mudou", m); c.classList.toggle("invalido", ruim); c.setAttribute("aria-invalid", String(ruim));
    mudou ||= m; invalido ||= ruim;
  }
  $("cfg-salvar").disabled = !mudou || invalido;
  $("cfg-desfazer").disabled = !mudou;
}
function coletar() {
  const nova = structuredClone(atual.cfg);
  for (const n of Object.keys(nova.BASE_FIXOS)) nova.BASE_FIXOS[n] = [];
  for (const c of campos()) {
    const [tipo, nome] = [c.dataset.k.slice(0, 1), c.dataset.k.slice(2)];
    if (c.value === "") continue;
    const v = Math.round(Number(c.value) * 100) / 100;
    if (tipo === "E") nova.EMP_MAP[nome][c.dataset.i] = v; else nova.BASE_FIXOS[nome][Number(c.dataset.i)] = v;
  }
  return nova;
}

async function salvar() {
  const nova = coletar(), dif = alteracoes(atual.cfg, nova);
  if (!dif.length) { desenhar(); return; }
  $("cfg-salvar").disabled = true;
  try {
    const agora = new Date(), u = sessaoGravada()?.user || {}, id = idDoLogin();
    const data = agora.toLocaleString("pt-BR", { timeZone: "America/Sao_Paulo", day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" }).replace(",", "");
    const historico = [{ data, por: u.displayName || u.username || "", alteracoes: dif }, ...atual.historico].slice(0, MAX_HISTORICO);
    // só grava por cima da versão que está na tela: se outra pessoa salvou antes, nada muda
    const r = await servidor(`config_noctus?chave=eq.${CHAVE}&atualizado_em=eq.${encodeURIComponent(atual.versao)}&select=atualizado_em`, {
      method: "PATCH", headers: { Prefer: "return=representation" },
      body: JSON.stringify({ valor: { ...nova, historico }, atualizado_em: agora.toISOString(), ...(id ? { atualizado_por: id } : {}) }),
    });
    const [linha] = await r.json();
    if (!linha) {
      await buscarConfiguracao(); desenhar();
      throw new Aviso("Outra pessoa alterou estes valores enquanto você editava. A tela já mostra os atuais: confira e altere de novo.");
    }
    atual = { cfg: nova, historico, versao: linha.atualizado_em };
    desenhar();
    $("msg-cfg").innerHTML = alerta("ok", `Valores salvos: ${dif.map((d) => `${esc(d.campo.replace(" — ", ": "))} de ${esc(d.antes.replaceAll(".", ","))} para ${esc(d.depois.replaceAll(".", ","))}`).join("; ")}.`);
  } catch (e) {
    conferirCampos();
    $("msg-cfg").innerHTML = alerta("erro", esc(msgErro(e, "Não foi possível salvar")));
  }
}

let ligado = false;
export async function abrirConfiguracoes() {
  if (!ligado) {
    ligado = true;
    $("cfg-corpo").addEventListener("input", conferirCampos);
    $("cfg-desfazer").addEventListener("click", desenhar);
    $("cfg-salvar").addEventListener("click", salvar);
    window.addEventListener("beforeunload", (e) => { if (!$("cfg-desfazer").disabled) e.preventDefault(); });
  } else if (!$("cfg-desfazer").disabled) return;      // voltou para a tela com edição pela metade: mantém
  $("msg-cfg").innerHTML = "";
  try {
    [admin] = await Promise.all([ehAdministrador(), buscarConfiguracao()]);
    desenhar();
  } catch (e) {
    $("cfg-corpo").innerHTML = "";
    $("msg-cfg").innerHTML = alerta("erro", esc(msgErro(e, "Não foi possível carregar os valores")));
  }
}
