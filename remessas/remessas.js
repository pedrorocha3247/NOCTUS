/**
 * Remessas — NOCTUS (28/12/2026). Validação e comparação de remessas em PDF, migradas do conferencia.app.
 *
 * Tudo é processado no navegador: os PDFs (nome de cliente, lote, valores) não saem do computador de quem usa e nada fica
 * guardado. Do servidor vem só a tabela de valores (configuracao.js). As regras estão em regras.js.
 */
import { $, esc, moeda, plural, alerta, msgErro, ligarAbas, ligarSolta, abrirModulo, baixar, libExcelJS, libJSZip } from "./comum.js";
import { listaArquivos, quadros, desenharTabela } from "./lista.js";
import { validarArquivos, compararArquivos, arquivoTrocado, MODOS } from "./regras.js";
import { relatorioValidacao, relatorioComparacao } from "./relatorio.js";
import { buscarConfiguracao, abrirConfiguracoes } from "./configuracao.js";

const FALHA_LOCAL = "Tente de novo; se continuar, avise o Rocha.";

/* ------------------------------------------------------------ leitor de PDF (Web Worker) */
let leitor = null;
function prepararLeitor() {
  if (leitor) return leitor;
  const endereco = new URL("./leitor.js", import.meta.url);
  endereco.search = new URL(import.meta.url).search;          // ?v=… : o navegador não reaproveita um leitor antigo
  const w = new Worker(endereco, { type: "module" });
  const espera = new Map();
  let n = 0;
  const l = { ler: (bytes) => l.pronto.then(() => new Promise((ok, falha) => { espera.set(++n, { ok, falha }); w.postMessage({ id: n, bytes }, [bytes]); })) };
  l.pronto = new Promise((ok, falha) => {
    w.onmessage = ({ data }) => {
      if (data.pronto) { ok(); return; }
      espera.get(data.id)?.ok(data.texto); espera.delete(data.id);
    };
    w.onerror = (e) => {
      const erro = new Error(`Leitor de PDF: ${e.message || "não carregou"}`);
      falha(erro); for (const x of espera.values()) x.falha(erro);
      espera.clear(); w.terminate(); leitor = null;          // a próxima tentativa começa do zero
    };
  });
  l.pronto.catch(() => {});
  return (leitor = l);
}
/** → { lidos: [{ nome, texto }], falhas: [nome] } */
async function lerPdfs(itens, aoAndar) {
  const lidos = [], falhas = [], l = prepararLeitor();
  for (const i of itens) {
    aoAndar(i.rel);
    const texto = await l.ler(await i.arquivo.arrayBuffer());
    if (texto) lidos.push({ nome: i.arquivo.name, texto }); else falhas.push(i.arquivo.name);
  }
  return { lidos, falhas };
}
class Aviso extends Error { constructor(m) { super(m); this.aviso = true; } }

/* ------------------------------------------------------------ peças comuns às duas abas */
const modo = (nome) => document.querySelector(`input[name="${nome}"]:checked`).value;
const ehPdf = (i) => /\.pdf$/i.test(i.rel);
const avisoLista = (titulo, itens) => alerta("atencao", itens.length <= 1 ? `${esc(titulo)} ${esc(itens[0] || "")}`
  : `<details><summary>${esc(titulo)}</summary><ul>${itens.slice(0, 200).map((x) => `<li>${esc(x)}</li>`).join("")}${itens.length > 200 ? `<li>e mais ${itens.length - 200}</li>` : ""}</ul></details>`);

/** O original conta só o primeiro valor quando a mesma parcela aparece duas vezes no lote; aqui a pessoa fica sabendo. */
const avisoRepetidas = (l, onde = "") => avisoLista(l.length > 1 ? `${l.length} cobranças repetidas no mesmo lote${onde} (só a primeira foi conferida)` : `Cobrança repetida no mesmo lote${onde}, só a primeira foi conferida:`,
  l.map((x) => `${x.Lote}, ${x.Cliente}: ${x.Parcela} de ${moeda(x.ignorado)} (conferida: ${moeda(x.usado)})`));

function ligarArquivos(id, msg, aoMudar) {
  const lista = listaArquivos(id, aoMudar);
  ligarSolta($(`solta-${id}`), $(`arq-${id}`), (novos) => {
    prepararLeitor();                                         // já vai carregando enquanto a pessoa confere
    const bons = novos.filter(ehPdf), rep = lista.somar(bons), t = [];
    if (bons.length < novos.length) t.push(alerta("erro", "Este módulo lê só arquivos PDF. Os outros ficaram de fora."));
    if (rep.length) t.push(alerta("atencao", `Já estava na lista: ${esc(rep.join(", "))}.`));
    $(msg).innerHTML = t.join("");
  });
  return lista;
}
/** Roda uma operação com o botão travado e o andamento escrito nele. */
async function executar(botao, msg, falhou, fazer) {
  const rotulo = botao.textContent;
  botao.disabled = true; $(msg).innerHTML = "";
  try { await fazer((t) => { botao.textContent = t; }); } catch (e) {
    $(msg).innerHTML = alerta("erro", esc(msgErro(e, falhou, e?.message?.startsWith("HTTP") || e instanceof TypeError ? undefined : FALHA_LOCAL)));
  } finally { botao.textContent = rotulo; botao.disabled = false; }
}
function mostrar(id) {
  const s = $(id);
  s.hidden = false; s.scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion:reduce)").matches ? "auto" : "smooth", block: "start" });
  s.focus({ preventScroll: true });
}

/* ------------------------------------------------------------ validação */
function ligarValidacao() {
  let resultado = null;
  const lista = ligarArquivos("val", "msg-val", () => { $("btn-val").disabled = !lista?.itens.length; });
  const nota = () => {
    $("nota-val").textContent = modo("modo-val") === "ccb_realiza" ? "No CCB/Realiza os valores não são conferidos: o relatório mostra só quais parcelas existem em cada lote." : "";
  };
  document.querySelectorAll('input[name="modo-val"]').forEach((r) => r.addEventListener("change", nota));

  $("btn-val").addEventListener("click", () => executar($("btn-val"), "msg-val", "A validação não foi concluída", async (andar) => {
    $("res-val").hidden = true; andar("Carregando valores…");
    const m = modo("modo-val"), cfg = await buscarConfiguracao(), itens = lista.itens;
    let n = 0;
    const { lidos, falhas } = await lerPdfs(itens, () => andar(`Lendo ${++n} de ${itens.length}…`));
    if (!lidos.length) throw new Aviso(`Não foi possível ler ${itens.length > 1 ? "nenhum dos PDFs" : "o PDF"}. Pode estar corrompido, com senha ou vazio.`);
    const r = resultado = validarArquivos(lidos, m, cfg);
    const d = r.divergencias.linhas.length, soPresenca = m === "ccb_realiza";
    $("res-val-tit").textContent = !r.totalLotes ? "Nenhum lote encontrado" : soPresenca ? "Parcelas localizadas" : d ? plural(d, "divergência encontrada", "divergências encontradas") : "Nenhuma divergência";
    $("res-val-sub").textContent = [MODOS[m], r.empreendimentos.join(", ")].filter(Boolean).join(" · ");
    $("num-val").innerHTML = quadros([{ rotulo: "Arquivos lidos", valor: lidos.length }, { rotulo: "Lotes", valor: r.totalLotes },
      { rotulo: "Divergências", valor: soPresenca ? "Não se aplica" : d, classe: soPresenca ? "" : d ? "ruim" : r.totalLotes ? "bom" : "" },
      { rotulo: "Lotes não classificados", valor: r.naoClassificados, classe: r.naoClassificados ? "alerta-n" : "" }]);
    const avisos = [];
    if (falhas.length) avisos.push(avisoLista(falhas.length > 1 ? `${falhas.length} arquivos não puderam ser lidos e ficaram de fora` : "Não foi possível ler, ficou de fora:", falhas));
    if (r.semLotes.length) avisos.push(avisoLista(r.semLotes.length > 1 ? `${r.semLotes.length} arquivos sem nenhum lote (podem ser imagem digitalizada)` : "Nenhum lote encontrado (pode ser imagem digitalizada):", r.semLotes));
    if (r.naoClassificados && m === "boleto") avisos.push(alerta("atencao", "Lotes não classificados têm um código de empreendimento desconhecido. Neles, Melhoramentos e Fundo de Transporte não são conferidos."));
    if (r.repetidas.length) avisos.push(avisoRepetidas(r.repetidas));
    $("avisos-val").innerHTML = avisos.join("");
    const cols = ["Empreendimento", "Lote", "Cliente", "Parcela", "Valor no Documento", "Valor Correto", "Diferença", ...(lidos.length > 1 ? ["Arquivo"] : [])];
    if (soPresenca || !r.totalLotes) $("tab-val").innerHTML = "";
    else desenharTabela($("tab-val"), { colunas: cols, linhas: r.divergencias.linhas }, "Todos os valores conferidos estão certos.",
      { "Valor no Documento": "No documento", "Valor Correto": "Correto" });
    mostrar("res-val");
  }));
  ligarDownload("val", "avisos-val", () => resultado, relatorioValidacao);
  nota();
}

function ligarDownload(k, msg, pegar, gerar) {
  $(`baixar-${k}`).addEventListener("click", async () => {
    const b = $(`baixar-${k}`), r = b.textContent;
    b.disabled = true; b.textContent = "Gerando…";
    try {
      const [ExcelJS, JSZip] = await Promise.all([libExcelJS(), libJSZip()]);
      baixar(await gerar({ ExcelJS, JSZip }, pegar(), $(`formato-${k}`).value));
    } catch (e) { $(msg).insertAdjacentHTML("afterbegin", alerta("erro", esc(msgErro(e, "O relatório não foi gerado", FALHA_LOCAL)))); }
    b.disabled = false; b.textContent = r;
  });
}

/* ------------------------------------------------------------ comparação */
function ligarComparacao() {
  let resultado = null;
  const habilitar = () => { $("btn-comp").disabled = !(ant?.itens.length && atu?.itens.length); };
  let ant = null, atu = null;
  ant = ligarArquivos("ant", "msg-comp", habilitar);
  atu = ligarArquivos("atu", "msg-comp", habilitar);
  const VISTAS = [["divergencias", "Valores alterados", "Nenhum valor mudou de um mês para o outro."], ["adicionados", "Lotes adicionados", "Nenhum lote novo."],
    ["removidos", "Lotes removidos", "Nenhum lote saiu."], ["parcelasNovas", "Parcelas novas", "Nenhuma parcela nova."], ["parcelasRemovidas", "Parcelas removidas", "Nenhuma parcela saiu."]];
  const vista = () => {
    const [k, , vazio] = VISTAS.find(([k]) => k === modo("vista-comp"));
    desenharTabela($("tab-comp"), resultado[k], vazio);
  };
  $("vistas-comp").addEventListener("change", vista);

  $("btn-comp").addEventListener("click", () => executar($("btn-comp"), "msg-comp", "A comparação não foi concluída", async (andar) => {
    $("res-comp").hidden = true; andar("Preparando…");
    const m = modo("modo-comp"), cfg = await buscarConfiguracao(), total = ant.itens.length + atu.itens.length;
    const trocado = [...ant.itens, ...atu.itens].find((i) => arquivoTrocado(i.arquivo.name, m, cfg));
    if (trocado) throw new Aviso(`"${trocado.arquivo.name}" parece ser de boleto (o nome termina com um empreendimento), mas o tipo escolhido é ${MODOS[m]}. Troque o tipo para Boleto ou renomeie o arquivo.`);
    let n = 0;
    const a = await lerPdfs(ant.itens, () => andar(`Lendo ${++n} de ${total}…`));
    const b = await lerPdfs(atu.itens, () => andar(`Lendo ${++n} de ${total}…`));
    const faltou = [!a.lidos.length && "mês anterior", !b.lidos.length && "mês atual"].filter(Boolean);
    if (faltou.length) throw new Aviso(`Não foi possível ler nenhum PDF do ${faltou.join(" nem do ")}. Pode estar corrompido, com senha ou vazio.`);
    const r = resultado = compararArquivos(a.lidos, b.lidos, m, cfg);
    const [mAnt, mAtu, mais, menos, alt] = r.resumo.linhas;
    const dif = Math.round((mAtu.TOTAIS - mAnt.TOTAIS) * 100) / 100;
    $("res-comp-tit").textContent = `Total ${dif < 0 ? "caiu" : dif > 0 ? "subiu" : "igual"}${dif ? ` R$ ${moeda(Math.abs(dif))}` : ""}`;
    $("res-comp-sub").textContent = `${MODOS[m]} · ${plural(a.lidos.length, "arquivo anterior", "arquivos anteriores")} e ${plural(b.lidos.length, "atual", "atuais")}`;
    const q = (rotulo, l, classe) => ({ rotulo, valor: l.LOTES, extra: `R$ ${l.TOTAIS < 0 ? "−" : ""}${moeda(Math.abs(l.TOTAIS))}`, classe });
    $("num-comp").innerHTML = quadros([q("Lotes no mês anterior", mAnt), q("Lotes no mês atual", mAtu), q("Adicionados", mais), q("Removidos", menos),
      q("Lotes com valor alterado", alt, alt.LOTES ? "alerta-n" : "")]);
    const falhas = [...a.falhas, ...b.falhas], avisos = [];
    if (falhas.length) avisos.push(avisoLista(falhas.length > 1 ? `${falhas.length} arquivos não puderam ser lidos e ficaram de fora` : "Não foi possível ler, ficou de fora:", falhas));
    if (!mAnt.LOTES || !mAtu.LOTES) avisos.push(alerta("atencao", `Nenhum lote encontrado no ${!mAnt.LOTES ? "mês anterior" : "mês atual"}. O PDF pode ser imagem digitalizada ou de outro tipo.`));
    if (r.repetidas.length) avisos.push(avisoRepetidas(r.repetidas, ", no mês atual"));
    $("avisos-comp").innerHTML = avisos.join("");
    $("vistas-comp").innerHTML = VISTAS.map(([k, t], i) => `<label><input type="radio" name="vista-comp" value="${k}"${i ? "" : " checked"}><span>${t} (${r[k].linhas.length})</span></label>`).join("");
    vista(); mostrar("res-comp");
  }));
  ligarDownload("comp", "avisos-comp", () => resultado, relatorioComparacao);
}

/* ------------------------------------------------------------ início */
/** A engrenagem do topo abre a tela de Configurações (#configuracoes); "Voltar" retorna à aba em que a pessoa estava, com os arquivos já escolhidos. */
abrirModulo("remessas", () => {
  let aba = "validacao", emCfg = false;
  const trocarTela = () => {
    const abrir = location.hash === "#configuracoes";
    if (abrir !== emCfg) window.scrollTo(0, 0);
    emCfg = abrir;
    $("modulo").classList.toggle("oculto", abrir); $("tela-cfg").classList.toggle("oculto", !abrir); $("abrir-cfg").classList.toggle("oculto", abrir);
    $("titulo").textContent = document.title = abrir ? "Configurações de Remessas" : "Remessas";
    $("voltar").href = abrir ? `#${aba}` : "../#/";
    if (abrir) { $("tela-cfg").focus(); abrirConfiguracoes(); }
  };
  const direto = location.hash === "#configuracoes";
  ligarValidacao(); ligarComparacao();
  ligarAbas($("abas"), (a) => { aba = a; });
  if (direto) history.replaceState(null, "", "#configuracoes");
  window.addEventListener("hashchange", trocarTela);
  trocarTela();
}).catch((e) => { try { window.NoctusErros?.registrar(e, "abrir Remessas"); } catch { /* segue */ } });
