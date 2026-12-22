// TKGM sayfasındaki MAIN world köprüsünden gelen yetki bilgisini
// uzantının service worker'ına aktarır.
window.addEventListener("message", event => {
  if (event.source !== window || event.origin !== location.origin) return;
  const message = event.data;
  if (!message || message.source !== "IS_TKGM_PAGE_BRIDGE") return;

  if (message.type === "AUTH_READY" && typeof message.bearer === "string" && message.bearer) {
    chrome.runtime.sendMessage({
      type: "TKGM_AUTH_READY",
      bearer: message.bearer
    }).catch(() => {});
  }
});

// Durum sorgusu popup tarafından doğrudan service worker'a yapılır.
// Burada GET_BRIDGE_STATUS mesajını tekrar sendMessage ile göndermek,
// mesajın bu content script'e yeniden ulaşmasına ve sonsuz döngüye neden oluyordu.
