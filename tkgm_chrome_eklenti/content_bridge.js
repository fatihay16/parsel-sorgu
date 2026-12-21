const pending = new Map();

window.addEventListener("message", event => {
  if (event.source !== window || event.origin !== window.location.origin) return;
  const message = event.data;
  if (!message || message.source !== "IS_TKGM_PAGE_BRIDGE") return;

  if (message.type === "AUTH_READY") {
    chrome.runtime.sendMessage({ type: "TKGM_AUTH_READY" }).catch(() => {});
    return;
  }

  if (message.type === "QUERY_RESULT") {
    chrome.runtime.sendMessage({
      type: "TKGM_QUERY_RESULT",
      requestId: message.requestId,
      result: message.result
    }).catch(() => {});
  }
});

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (!message || message.type !== "RUN_TKGM_QUERY") return;
  window.postMessage({
    source: "IS_TKGM_EXTENSION",
    type: "QUERY",
    requestId: message.requestId,
    job: message.job
  }, window.location.origin);
  sendResponse({ accepted: true });
  return true;
});