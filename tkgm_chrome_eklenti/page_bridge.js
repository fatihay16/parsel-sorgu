(() => {
  if (window.__IS_TKGM_PAGE_BRIDGE__) return;
  Object.defineProperty(window, "__IS_TKGM_PAGE_BRIDGE__", { value: true });
  let bearer = "";
  const SOURCE = "IS_TKGM_PAGE_BRIDGE";
  function publish(type, extra = {}) {
    window.postMessage({ source: SOURCE, type, ...extra }, window.location.origin);
  }
  function readAuthorization(headers) {
    try {
      if (!headers) return "";
      if (headers instanceof Headers) return headers.get("authorization") || "";
      if (Array.isArray(headers)) {
        const pair = headers.find(x => String(x[0]).toLowerCase() === "authorization");
        return pair ? String(pair[1]) : "";
      }
      for (const [key, value] of Object.entries(headers)) {
        if (key.toLowerCase() === "authorization") return String(value);
      }
    } catch (_) {}
    return "";
  }
  function capture(value) {
    const raw = String(value || "").trim();
    const match = raw.match(/^Bearer\s+(.+)$/i);
    if (!match || !match[1]) return;
    if (match[1] !== bearer) {
      bearer = match[1];
      publish("AUTH_TOKEN", { token: bearer });
      publish("AUTH_READY");
    }
  }
  const originalFetch = window.fetch;
  window.fetch = function(input, init) {
    try {
      capture(readAuthorization(init && init.headers));
      if (input && input.headers) capture(readAuthorization(input.headers));
    } catch (_) {}
    return originalFetch.apply(this, arguments);
  };
  const originalSetRequestHeader = XMLHttpRequest.prototype.setRequestHeader;
  XMLHttpRequest.prototype.setRequestHeader = function(name, value) {
    if (String(name).toLowerCase() === "authorization") capture(value);
    return originalSetRequestHeader.apply(this, arguments);
  };
  // Python sorgusu artık service worker tarafından, eklentinin host izniyle yapılır.
  // Böylece TKGM sayfasının CORS kısıtına takılmaz.
  window.addEventListener("message", event => {
    if (event.source !== window || event.origin !== window.location.origin) return;
    const message = event.data;
    if (!message || message.source !== "IS_TKGM_EXTENSION" || message.type !== "PING") return;
    publish("PAGE_BRIDGE_READY");
  });
})();