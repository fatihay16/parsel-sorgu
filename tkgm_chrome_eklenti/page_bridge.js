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
    if (!raw) return;
    const match = raw.match(/^Bearer\s+(.+)$/i);
    if (!match) return;
    if (match[1] !== bearer) {
      bearer = match[1];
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

  window.addEventListener("message", async event => {
    if (event.source !== window || event.origin !== window.location.origin) return;
    const message = event.data;
    if (!message || message.source !== "IS_TKGM_EXTENSION" || message.type !== "QUERY") return;

    const requestId = String(message.requestId || "");
    const job = message.job || {};
    if (!requestId) return;

    if (!bearer) {
      publish("QUERY_RESULT", {
        requestId,
        result: { ok: false, error: "TKGM oturumuna ait yetkili istek henüz yakalanmadı. TKGM sayfasını yenileyip oturum açın." }
      });
      return;
    }

    const mahalleId = String(job.mahalleId ?? "").trim();
    const ada = String(job.ada ?? "").trim() || "0";
    const parsel = String(job.parsel ?? "").trim();
    if (!/^\d+$/.test(mahalleId) || !/^\d+$/.test(ada) || !/^\d+$/.test(parsel)) {
      publish("QUERY_RESULT", {
        requestId,
        result: { ok: false, error: "Mahalle ID, ada ve parsel sayısal olmalıdır. Boş ada 0 olarak gönderilir." }
      });
      return;
    }

    const url = "https://cbsapi.tkgm.gov.tr/megsiswebapi.v8.1/api/parsel/"
      + encodeURIComponent(mahalleId) + "/" + encodeURIComponent(ada) + "/" + encodeURIComponent(parsel);

    try {
      const response = await originalFetch.call(window, url, {
        method: "GET",
        headers: {
          "Accept": "application/json, text/plain, */*",
          "Authorization": "Bearer " + bearer
        },
        credentials: "include"
      });
      const raw = await response.text();
      let data;
      try { data = JSON.parse(raw); } catch (_) { data = raw; }
      if (!response.ok) {
        const detail = typeof data === "string" ? data : JSON.stringify(data);
        publish("QUERY_RESULT", {
          requestId,
          result: { ok: false, status: response.status, error: detail || ("TKGM HTTP " + response.status) }
        });
        return;
      }
      publish("QUERY_RESULT", { requestId, result: { ok: true, status: response.status, data } });
    } catch (error) {
      publish("QUERY_RESULT", {
        requestId,
        result: { ok: false, error: String(error && error.message || error) }
      });
    }
  });
})();