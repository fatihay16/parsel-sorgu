window.addEventListener("message", event => {
  if (event.source !== window || event.origin !== location.origin) return;
  const message = event.data;
  if (!message || message.source !== "IS_TKGM_PAGE_BRIDGE") return;
  if (message.type === "AUTH_READY" && typeof message.bearer === "string" && message.bearer) {
    chrome.runtime.sendMessage({ type: "TKGM_AUTH_READY", bearer: message.bearer }).catch(() => {});
  }
});

chrome.runtime.onMessage.addListener((message, sender, reply) => {
  if (message?.type === "GET_BRIDGE_STATUS") {
    chrome.runtime.sendMessage({ type: "GET_BRIDGE_STATUS" }).then(reply).catch(() => reply({}));
    return true;
  }
});
