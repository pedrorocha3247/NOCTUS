/**
 * Conversão de Arquivos — anúncio do módulo (29/12/2026, pedido do Rocha), com o mesmo comportamento do da Conferência:
 * link "Assistir ao anúncio" abaixo do título e abertura automática uma vez por usuário.
 * O link só aparece se o vídeo estiver publicado, e o vídeo só é baixado ao abrir. A versão deitada vai para telas largas e a em pé,
 * para o celular; se só uma existir, usa essa. Fecha no ✕, no Esc ou clicando fora, sempre parando o som.
 */
import { $, idDoLogin, servidor } from "../remessas/comum.js";

export async function ligarAnuncio() {
  const btn = $("btn-anuncio"), modal = $("anuncio-modal"), video = $("anuncio-video"), som = $("anuncio-som"), erro = $("anuncio-erro");
  if (!btn || !modal || !video) return;
  const fontes = { h: video.dataset.horizontal, v: video.dataset.vertical }, existe = {};
  let antes = null;

  const tecla = (e) => {
    if (e.key === "Escape") { fechar(); return; }
    if (e.key !== "Tab") return;                     // o foco não sai da janela aberta
    const alvos = [$("anuncio-fechar"), video, som].filter((x) => !x.hidden), i = alvos.indexOf(document.activeElement);
    e.preventDefault();
    alvos[(i + (e.shiftKey ? alvos.length - 1 : 1)) % alvos.length].focus();
  };
  function fechar() {
    if (modal.hidden) return;
    video.pause();
    modal.hidden = true;
    document.removeEventListener("keydown", tecla);
    antes?.focus?.();
  }
  function abrir(automatico) {
    const quer = innerWidth >= innerHeight ? "h" : "v", usa = existe[quer] ? quer : (quer === "h" ? "v" : "h");
    modal.querySelector(".anuncio-caixa").classList.toggle("h", usa === "h");
    if (video.dataset.atual !== usa) { video.src = fontes[usa]; video.dataset.atual = usa; }
    antes = automatico ? btn : document.activeElement;
    erro.hidden = true; som.hidden = true; modal.hidden = false;
    document.addEventListener("keydown", tecla);
    video.currentTime = 0; video.muted = false;
    video.play()?.catch((e) => {
      if (e?.name !== "NotAllowedError") return;     // aberto sem clique, o navegador só deixa tocar mudo
      video.muted = true;
      video.play().catch(() => {});
      som.hidden = false;
    });
    $("anuncio-fechar").focus();
  }

  btn.addEventListener("click", () => abrir(false));
  $("anuncio-fechar").addEventListener("click", fechar);
  modal.addEventListener("click", (e) => { if (e.target === modal) fechar(); });
  som.addEventListener("click", () => { video.muted = false; som.hidden = true; video.focus(); video.play().catch(() => {}); });
  video.addEventListener("volumechange", () => { if (!video.muted) som.hidden = true; });
  video.addEventListener("error", () => { erro.hidden = false; });
  video.addEventListener("ended", () => { video.currentTime = 0; });

  // pergunta só o cabeçalho de cada arquivo (não baixa o vídeo)
  await Promise.all(["h", "v"].map((k) => fetch(fontes[k], { method: "HEAD", cache: "no-store" })
    .then((r) => { if (r.ok) existe[k] = true; }).catch(() => {})));
  if (!existe.h && !existe.v) return;
  btn.hidden = false;

  if (await jaViu()) return;
  if (!$("lista-tel").children.length && !$("lista-con").children.length) abrir(true);   // já escolheu arquivo: não interrompe
}

/**
 * Já viu? Responde e deixa marcado (antes de tocar: fechar cedo também conta). A marca fica no navegador E no servidor
 * (preferencias_noctus, junto do tema), então outro computador não repete. A Conferência regrava as preferências só com as
 * chaves dela e apaga esta; por isso a marca volta ao servidor sempre que falta lá.
 * As demais preferências, inclusive a hora ("em") que decide qual tema vale, sobem como vieram.
 */
async function jaViu() {
  const id = idDoLogin(), chave = `noctus.anuncio-conversao.visto.${id}`;
  if (!id) return true;                              // sem login não há a quem atribuir
  let local = false, prefs = null;
  try { local = localStorage.getItem(chave) === "1"; } catch { /* sem armazenamento */ }
  try {
    const r = await servidor("preferencias_noctus?select=prefs", { signal: AbortSignal.timeout(5000) });
    prefs = (await r.json())[0]?.prefs || {};
  } catch { /* sem resposta: vale a marca deste navegador */ }
  const visto = local || prefs?.anuncioConversaoVisto === true;
  let marcado = true;
  try { localStorage.setItem(chave, "1"); } catch { marcado = false; }
  if (prefs && prefs.anuncioConversaoVisto !== true) {
    servidor("preferencias_noctus?on_conflict=auth_user_id", { method: "POST", headers: { Prefer: "resolution=merge-duplicates,return=minimal" },
      body: JSON.stringify({ auth_user_id: id, prefs: { ...prefs, anuncioConversaoVisto: true } }) }).catch(() => {});
    marcado = true;
  }
  return visto || !marcado;                          // sem onde marcar, não abre (abriria sempre)
}
