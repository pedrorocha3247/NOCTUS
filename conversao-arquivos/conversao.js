/**
 * Conversão de Arquivos — NOCTUS (28/12/2026), migrado do conferencia.app.
 * Telegramas: .txt ou planilha do SMT/SAC → .csv dos Correios. Conciliação: RELRegistroConc → 7 colunas.
 * Tudo é convertido no navegador: nada é enviado nem guardado.
 */
import { $, esc, plural, alerta, msgErro, ligarAbas, ligarSolta, abrirModulo, baixar, libExcelJS, libJSZip, libXLSX } from "../remessas/comum.js";
import { listaArquivos, quadros } from "../remessas/lista.js";
import { converterEnvio, ehPlanilha, ehTxt } from "./correios.js";
import { converterConciliacao } from "./conciliacao.js";
import { ligarAnuncio } from "./anuncio.js";

const FALHA = "Confira se o arquivo está certo e tente de novo; se continuar, avise o Rocha.";
const lerItens = (itens) => Promise.all(itens.map(async (i) => ({ rel: i.rel, bytes: new Uint8Array(await i.arquivo.arrayBuffer()) })));

async function executar(botao, msg, res, fazer) {
  const rotulo = botao.textContent;
  botao.disabled = true; botao.setAttribute("aria-busy", "true"); botao.textContent = "Convertendo…"; $(msg).innerHTML = ""; $(res).hidden = true;
  try {
    await fazer();
    $(res).hidden = false; $(res).scrollIntoView({ block: "nearest" }); $(res).focus({ preventScroll: true });
  } catch (e) { $(msg).innerHTML = alerta("erro", esc(msgErro(e, "O arquivo não foi convertido", FALHA))); }
  botao.textContent = rotulo; botao.removeAttribute("aria-busy"); botao.disabled = false;
}

/* ------------------------------------------------------------ telegramas */
const TIPOS = {
  pasta: { titulo: "Clique ou arraste a pasta do dia", ajuda: "Uma subpasta por modelo, com os .txt ou as planilhas dentro", aceita: "", serve: (i) => ehTxt(i.rel) || ehPlanilha(i.rel), erro: "Não encontrei .txt nem planilha nessa pasta." },
  zip: { titulo: "Clique ou arraste o .zip", ajuda: "A pasta do dia compactada, com .txt ou planilhas", aceita: ".zip", serve: (i) => /\.zip$/i.test(i.rel), erro: "Escolha um arquivo .zip." },
  planilha: { titulo: "Clique ou arraste a planilha", ajuda: 'Planilha do SMT/SAC com a aba "INSIRA OS DADOS", .xls ou .xlsx', aceita: ".xls,.xlsx", serve: (i) => ehPlanilha(i.rel), erro: "Escolha uma planilha .xls ou .xlsx." },
};
function ligarTelegramas() {
  let feito = null, lista = null;
  const tipo = () => document.querySelector('input[name="tipo-tel"]:checked').value;
  lista = listaArquivos("tel", () => { $("btn-tel").disabled = !lista?.itens.length; });
  const trocarTipo = () => {
    const t = TIPOS[tipo()], arq = $("arq-tel");
    $("solta-tel").querySelector("strong").textContent = t.titulo;
    $("solta-tel").querySelector(".solta__ajuda").textContent = t.ajuda;
    arq.accept = t.aceita; arq.webkitdirectory = tipo() === "pasta"; arq.multiple = tipo() === "pasta";
    lista.trocar([]); $("msg-tel").innerHTML = ""; $("res-tel").hidden = true;
  };
  document.querySelectorAll('input[name="tipo-tel"]').forEach((r) => r.addEventListener("change", trocarTipo));
  ligarSolta($("solta-tel"), $("arq-tel"), (novos) => {
    const t = TIPOS[tipo()], bons = novos.filter(t.serve).filter((i) => !i.rel.split("/").includes("_SAIDA"));
    $("msg-tel").innerHTML = bons.length ? "" : alerta("erro", esc(t.erro));
    if (bons.length) { lista.trocar(tipo() === "pasta" ? bons : bons.slice(0, 1)); $("res-tel").hidden = true; }
  });
  $("btn-tel").addEventListener("click", () => executar($("btn-tel"), "msg-tel", "res-tel", async () => {
    const [XLSX, JSZip] = await Promise.all([libXLSX(), libJSZip()]);
    const r = feito = await converterEnvio({ XLSX, JSZip }, tipo(), await lerItens(lista.itens));
    $("res-tel-tit").textContent = plural(r.nacionais + r.internacionais, "telegrama convertido", "telegramas convertidos");
    $("res-tel-sub").textContent = r.nomeZip;
    $("num-tel").innerHTML = quadros([{ rotulo: "Modelos", valor: r.modelos.length }, { rotulo: "Nacionais", valor: r.nacionais },
      { rotulo: "Internacionais", valor: r.internacionais, classe: r.internacionais ? "alerta-n" : "" }]);
    const a = [];
    if (r.internacionais) a.push("Os internacionais saem em um arquivo separado. Endereço de fora com UF brasileira não é reconhecido: confira.");
    if (r.quebradas) a.push(`${plural(r.quebradas, "célula tem", "células têm")} # ou quebra de linha, o que desloca os campos do registro. Corrija na planilha e converta de novo.`);
    if (r.datas) a.push(`${plural(r.datas, "data da planilha .xlsx saiu", "datas da planilha .xlsx saíram")} no formato 2026-05-28 00:00:00. Para sair 28/05/2026, salve a planilha como .xls ou digite a data como texto.`);
    if (r.letrasPerdidas) a.push(`${plural(r.letrasPerdidas, "letra não existe", "letras não existem")} no formato dos Correios e viraram "?". Procure por "?" nos arquivos.`);
    $("avisos-tel").innerHTML = a.map((t) => alerta("atencao", esc(t))).join("");
    $("tab-tel").innerHTML = `<table class="tabela"><thead><tr><th scope="col">Modelo</th><th scope="col">Arquivo</th><th scope="col" class="num">Nacionais</th><th scope="col" class="num">Internacionais</th></tr></thead><tbody>` +
      r.modelos.map((m) => `<tr><td><strong>${esc(m.modelo)}</strong></td><td>${esc(m.arquivo)}${m.arquivoInternacional ? `<br>${esc(m.arquivoInternacional)}` : ""}</td><td class="num">${m.nacionais}</td><td class="num">${m.internacionais}</td></tr>`).join("") + "</tbody></table>";
  }));
  $("baixar-tel").addEventListener("click", () => baixar({ nome: feito.nomeZip, bytes: feito.zip, tipo: "application/zip" }));
  trocarTipo();
}

/* ------------------------------------------------------------ conciliação */
function ligarConciliacao() {
  let feito = null, lista = null;
  lista = listaArquivos("con", () => { $("btn-con").disabled = !lista?.itens.length; });
  ligarSolta($("solta-con"), $("arq-con"), (novos) => {
    const [bom] = novos.filter((i) => ehPlanilha(i.rel));
    $("msg-con").innerHTML = bom ? "" : alerta("erro", "Envie um arquivo .xls ou .xlsx.");
    if (bom) { lista.trocar([bom]); $("res-con").hidden = true; }
  });
  $("btn-con").addEventListener("click", () => executar($("btn-con"), "msg-con", "res-con", async () => {
    const [XLSX, ExcelJS] = await Promise.all([libXLSX(), libExcelJS()]);
    const [{ rel, bytes }] = await lerItens(lista.itens);
    const r = feito = await converterConciliacao({ XLSX, ExcelJS }, bytes, rel);
    $("res-con-tit").textContent = plural(r.total, "lançamento organizado", "lançamentos organizados");
    $("res-con-sub").textContent = r.nome;
    $("num-con").innerHTML = quadros(r.secoes.map((s) => ({ rotulo: s.nome, valor: s.qtde })));
  }));
  $("baixar-con").addEventListener("click", () => baixar(feito));
}

abrirModulo("conversao-arquivos", () => { ligarTelegramas(); ligarConciliacao(); ligarAbas($("abas")); ligarAnuncio(); })
  .catch((e) => { try { window.NoctusErros?.registrar(e, "abrir Conversão de Arquivos"); } catch { /* segue */ } });
