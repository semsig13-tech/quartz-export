import { convert } from "./libreoffice.js";

const send = (message, transfer = []) => parent.postMessage(message, "*", transfer);

window.addEventListener("message", async (event) => {
  if (event.source !== parent || !event.data || event.data.type !== "tdoc-pdf-convert") return;
  const { id, name, bytes } = event.data;
  try {
    if (typeof WebAssembly.Suspending !== "function") {
      throw new Error("Для конвертации PDF нужен браузер Chromium 137 или новее с поддержкой WebAssembly JSPI.");
    }
    const [result] = await convert([{ name, bytes }], "pdf", {
      version: "tdoc-1",
      timeoutMs: 10 * 60 * 1000,
    });
    if (!result?.bytes) throw new Error("LibreOffice не вернул PDF-файл.");
    send({ type: "tdoc-pdf-result", id, name: result.name, bytes: result.bytes }, [result.bytes]);
  } catch (error) {
    send({ type: "tdoc-pdf-error", id, error: error instanceof Error ? error.message : String(error) });
  }
});

send({ type: "tdoc-pdf-ready" });
