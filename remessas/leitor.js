/** Remessas — leitura dos PDFs fora da tela (Web Worker), para a página não travar. Recebe { id, bytes }, devolve { id, texto }. */
import * as mupdf from "../remessas/vendor/mupdf.js";
import { extrairTexto } from "./extrator.js";

self.onmessage = ({ data }) => {
  let erro = null;
  const texto = data.bytes ? extrairTexto(mupdf, new Uint8Array(data.bytes), (e) => { erro = String(e?.message || e).slice(0, 200); }) : "";
  self.postMessage({ id: data.id, texto, erro });
};
self.postMessage({ pronto: true });
