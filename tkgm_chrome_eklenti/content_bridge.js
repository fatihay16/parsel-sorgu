window.addEventListener("message", event => {
  if (event.source !== window || event.origin !== window.location.origin) return;
  const message = event.data;
  if (!message || message.source !== "IS_TKGM_PAGE_BRIDGE") return;
  if (message.type === "AUTH_TOKEN" && typeof message.token === "string") {
    chrome.runtime.sendMessage({ type: "TKGM_AUTH_TOKEN", token: message.token }).catch(() => {});
  } else if (message.type === "AUTH_READY") {
    chrome.runtime.sendMessage({ type: "TKGM_AUTH_READY" }).catch(() => {});
  }
});