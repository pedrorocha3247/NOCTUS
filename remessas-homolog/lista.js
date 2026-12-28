/** Remessas e Conversão de Arquivos — lista de arquivos escolhidos, tabela com busca e quadros de números. */
import { $, esc, moeda, inteiro } from "./comum.js";

const X = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>';
const tamanho = (b) => (b < 1048576 ? `${Math.max(1, Math.round(b / 1024))} KB` : `${moeda(b / 1048576)} MB`);

/** Guarda os arquivos de uma área e redesenha a lista. */
export function listaArquivos(id, aoMudar) {
  let itens = [];
  const desenhar = () => {
    $(`lista-${id}`).innerHTML = itens.map((i, n) => `<li><span class="nome">${esc(i.rel)}</span><span class="tam">${tamanho(i.arquivo.size)}</span>` +
      `<button type="button" class="tirar" data-n="${n}" aria-label="Tirar ${esc(i.rel)}" title="Tirar">${X}</button></li>`).join("");
    $(`solta-${id}`).classList.toggle("cheia", itens.length > 0);
    aoMudar();
  };
  $(`lista-${id}`).addEventListener("click", (e) => {
    const b = e.target.closest(".tirar");
    if (b) { itens.splice(Number(b.dataset.n), 1); desenhar(); }
  });
  return {
    get itens() { return itens; },
    /** O mesmo arquivo duas vezes contaria os lotes em dobro: entra uma vez só. Devolve os repetidos. */
    somar(novos) {
      const chave = (i) => `${i.rel}|${i.arquivo.size}|${i.arquivo.lastModified}`, tem = new Set(itens.map(chave)), rep = [];
      for (const n of novos) if (tem.has(chave(n))) rep.push(n.rel); else { tem.add(chave(n)); itens.push(n); }
      desenhar();
      return rep;
    },
    trocar(novos) { itens = [...novos]; desenhar(); },
  };
}

/** numeros: [{ rotulo, valor, extra, classe }] */
export const quadros = (ns) => ns.map((n) => `<div class="numero ${n.classe || ""}"><dt>${esc(n.rotulo)}</dt>` +
  `<dd>${typeof n.valor === "number" ? inteiro(n.valor) : esc(n.valor)}${n.extra ? `<small>${esc(n.extra)}</small>` : ""}</dd></div>`).join("");

const NUMERICAS = /^(Valor|Total|Diferença)/;
const LOTE_DE_LINHAS = 200;
const semAcento = (t) => String(t ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
function celula(col, v) {
  if (col === "Diferença") return `<td class="num ${v < 0 ? "menos" : "mais"}">${v < 0 ? "−" : "+"}${moeda(Math.abs(v))}</td>`;
  if (NUMERICAS.test(col)) return `<td class="num">${v == null ? "—" : typeof v === "number" ? moeda(v) : esc(v.replaceAll(".", ","))}</td>`;
  return `<td${col === "Lote" || col === "Empreendimento" ? ' class="nowrap"' : ""}>${esc(v === "NAO_CLASSIFICADO" ? "Não classificado" : v)}</td>`;
}
/** Tabela com busca; mostra de 200 em 200 para não travar com remessas grandes. */
export function desenharTabela(alvo, { colunas, linhas }, vazio, titulos = {}) {
  if (!linhas.length) { alvo.innerHTML = `<div class="rolagem" style="margin-top:1.25rem"><table class="tabela"><tbody><tr><td class="vazia">${esc(vazio)}</td></tr></tbody></table></div>`; return; }
  alvo.innerHTML = `<div class="filtro"><input type="search" class="campo" placeholder="Buscar lote, cliente ou parcela" aria-label="Buscar na tabela" autocomplete="off"><span class="sub" aria-live="polite"></span></div>` +
    `<div class="rolagem" tabindex="0" role="region" aria-label="Resultado"><table class="tabela"><thead><tr>${colunas.map((c) => `<th scope="col"${NUMERICAS.test(c) ? ' class="num"' : ""}>${esc(titulos[c] || c)}</th>`).join("")}</tr></thead><tbody></tbody></table></div>` +
    `<button type="button" class="botao mais-linhas" hidden>Mostrar mais</button>`;
  const corpo = alvo.querySelector("tbody"), conta = alvo.querySelector(".filtro .sub"), busca = alvo.querySelector("input"), mais = alvo.querySelector(".mais-linhas");
  const textos = linhas.map((l) => semAcento(colunas.map((c) => (typeof l[c] === "number" ? moeda(l[c]) : l[c])).join(" ")));
  let ate = LOTE_DE_LINHAS;
  const pintar = () => {
    const t = semAcento(busca.value.trim()), achadas = t ? linhas.filter((_, i) => textos[i].includes(t)) : linhas;
    corpo.innerHTML = achadas.slice(0, ate).map((l) => `<tr>${colunas.map((c) => celula(c, l[c])).join("")}</tr>`).join("") ||
      `<tr><td class="vazia" colspan="${colunas.length}">Nada encontrado para essa busca.</td></tr>`;
    conta.textContent = t ? `${inteiro(achadas.length)} de ${inteiro(linhas.length)}` : "";
    mais.hidden = achadas.length <= ate;
  };
  busca.addEventListener("input", () => { ate = LOTE_DE_LINHAS; pintar(); });
  mais.addEventListener("click", () => { ate += LOTE_DE_LINHAS * 5; pintar(); });
  pintar();
}
