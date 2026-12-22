// TKGM sayfasındaki MAIN world köprüsüyle uzantı service worker'ı arasında
// sorgu ve sonuç aktarımını sağlar.
window.addEventListener("message", event => {
  if (event.source !== window || event.origin !== location.origin) return;
  const message = event.data;
  if (!message || message.source !== "IS_TKGM_PAGE_BRIDGE") return;

  if (message.type === "AUTH_READY" && typeof message.bearer === "string" && message.bearer) {
    chrome.runtime.sendMessage({
      type: "TKGM_AUTH_READY",
      bearer: message.bearer
    }).catch(() => {});
    return;
  }

  if (message.type === "QUERY_RESULT" && typeof message.requestId === "string") {
    chrome.runtime.sendMessage({
      type: "TKGM_QUERY_RESULT",
      requestId: message.requestId,
      result: message.result
    }).catch(() => {});
  }
});

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.type !== "TKGM_RUN_QUERY" || !message.requestId || !message.job) return false;
  window.postMessage({
    source: "IS_TKGM_EXTENSION",
    type: "QUERY",
    requestId: message.requestId,
    job: message.job
  }, location.origin);
  sendResponse({ ok: true });
  return true;
});
