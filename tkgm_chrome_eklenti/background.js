const LOCAL = "http://127.0.0.1:8765";
let pollRunning = false;
const pendingQueries = new Map();

async function localFetch(path, options = {}) {
  const response = await fetch(LOCAL + path, {
    cache: "no-store",
    ...options,
    headers: { "Content-Type": "application/json", ...(options.headers || {}) }
  });
  if (!response.ok) throw new Error("Yerel köprü HTTP " + response.status);
  return response.json();
}

async function finish(jobId, result) {
  await localFetch("/sonuc", {
    method: "POST",
    body: JSON.stringify({ jobId, result })
  });
}

async function deliver(job) {
  if (job.action === "prepare") {
    try {
      const tabs = await chrome.tabs.query({ url: "https://parselsorgu.tkgm.gov.tr/*" });
      const saved = await chrome.storage.session.get(["authTabId", "authReady", "tkgmBearer"]);
      const savedTabExists = tabs.some(t => t.id === saved.authTabId);
      if (saved.authReady && saved.tkgmBearer && savedTabExists) {
        await finish(job.jobId, { ok: true, data: { ready: true, reused: true } });
        return;
      }
      await chrome.storage.session.remove(["authTabId", "authReady", "tkgmBearer"]);
      let tab = tabs.find(t => Number.isInteger(t.id));
      if (tab) {
        await chrome.tabs.reload(tab.id);
      } else {
        tab = await chrome.tabs.create({ url: "https://parselsorgu.tkgm.gov.tr/" });
      }
      const deadline = Date.now() + 30000;
      while (Date.now() < deadline) {
        const state = await chrome.storage.session.get(["authTabId", "authReady", "tkgmBearer"]);
        if (state.authReady && state.authTabId === tab.id && state.tkgmBearer) {
          await finish(job.jobId, { ok: true, data: { ready: true, tabId: tab.id } });
          return;
        }
        await new Promise(resolve => setTimeout(resolve, 500));
      }
      await finish(job.jobId, {
        ok: false,
        error: "TKGM sekmesi açıldı/yenilendi ancak yetkili oturum bilgisi alınamadı. TKGM girişinizin açık olduğundan emin olun."
      });
    } catch (error) {
      await finish(job.jobId, { ok: false, error: "TKGM bağlantısı hazırlanamadı: " + String(error?.message || error) }).catch(() => {});
    }
    return;
  }

  const { authTabId, authReady, tkgmBearer } = await chrome.storage.session.get(["authTabId", "authReady", "tkgmBearer"]);
  if (!authReady || !Number.isInteger(authTabId) || !tkgmBearer) {
    await finish(job.jobId, { ok: false, error: "TKGM yetkili oturumu bulunamadı. TKGM sekmesini yenileyip oturum açın." });
    return;
  }

  // İl, ilçe ve mahalle listeleri de aynı doğrulanmış oturumla alınır.
  if (job.action === "api_get") {
    const endpoint = String(job.endpoint || "").replace(/^\/+/, "");
    if (!/^idariYapi\/[A-Za-z0-9_/-]+$/i.test(endpoint)) {
      await finish(job.jobId, { ok: false, error: "İzin verilmeyen TKGM liste adresi." });
      return;
    }
    const url = "https://cbsapi.tkgm.gov.tr/megsiswebapi.v8.1/api/" + endpoint;
    try {
      const response = await fetch(url, {
        method: "GET",
        headers: { "Accept": "application/json, text/plain, */*", "Authorization": "Bearer " + tkgmBearer },
        credentials: "include",
        cache: "no-store"
      });
      const raw = await response.text();
      let data;
      try { data = JSON.parse(raw); } catch (_) { data = raw; }
      if (!response.ok) {
        await finish(job.jobId, { ok: false, status: response.status, error: typeof data === "string" ? data : JSON.stringify(data) });
        return;
      }
      await finish(job.jobId, { ok: true, status: response.status, data });
    } catch (error) {
      await finish(job.jobId, { ok: false, error: "TKGM idari liste bağlantısı kurulamadı: " + String(error?.message || error) }).catch(() => {});
    }
    return;
  }

  const mahalleId = String(job.mahalleId ?? "").trim();
  const ada = String(job.ada ?? "").trim() || "0";
  const parsel = String(job.parsel ?? "").trim();
  if (!/^\d+$/.test(mahalleId) || !/^\d+$/.test(ada) || !/^\d+$/.test(parsel)) {
    await finish(job.jobId, { ok: false, error: "Mahalle ID, ada ve parsel sayısal olmalıdır." });
    return;
  }

  // İstek TKGM sayfasından değil, cbsapi host izni bulunan uzantı service worker'ından yapılır.
  // Böylece sayfa kaynaklı CORS engeline takılmaz; Bearer yalnızca session belleğinde kalır.
  const url = "https://cbsapi.tkgm.gov.tr/megsiswebapi.v8.1/api/parsel/"
    + encodeURIComponent(mahalleId) + "/" + encodeURIComponent(ada) + "/" + encodeURIComponent(parsel);
  try {
    const response = await fetch(url, {
      method: "GET",
      headers: {
        "Accept": "application/json, text/plain, */*",
        "Authorization": "Bearer " + tkgmBearer
      },
      credentials: "include",
      cache: "no-store"
    });
    const raw = await response.text();
    let data;
    try { data = JSON.parse(raw); } catch (_) { data = raw; }
    if (!response.ok) {
      await finish(job.jobId, {
        ok: false,
        status: response.status,
        error: typeof data === "string" ? data : JSON.stringify(data)
      });
      return;
    }
    await finish(job.jobId, { ok: true, status: response.status, data });
  } catch (error) {
    await finish(job.jobId, {
      ok: false,
      error: "TKGM API bağlantısı kurulamadı: " + String(error?.message || error)
    }).catch(() => {});
  }
}

async function pollLoop() {
  if (pollRunning) return;
  pollRunning = true;
  while (true) {
    try {
      const data = await localFetch("/bekleyen?wait=20");
      if (data?.job) await deliver(data.job);
    } catch (_) {
      await new Promise(resolve => setTimeout(resolve, 2000));
    }
  }
}

chrome.runtime.onInstalled.addListener(() => pollLoop());
chrome.runtime.onStartup.addListener(() => pollLoop());

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.type === "TKGM_AUTH_READY" && typeof message.bearer === "string" && message.bearer) {
    chrome.storage.session.set({
      tkgmBearer: message.bearer,
      authReady: true,
      authTabId: sender.tab?.id ?? null
    }).then(() => sendResponse?.({ ok: true }));
    return true;
  }
  if (message?.type === "TKGM_QUERY_RESULT" && typeof message.requestId === "string") {
    const resolve = pendingQueries.get(message.requestId);
    if (resolve) {
      pendingQueries.delete(message.requestId);
      resolve(message.result);
    }
    sendResponse?.({ ok: Boolean(resolve) });
    return true;
  }
  if (message?.type === "GET_BRIDGE_STATUS") {
    Promise.all([
      chrome.storage.session.get(["authReady", "authTabId"]),
      localFetch("/durum")
    ]).then(([status, local]) => sendResponse({ ...status, local }))
      .catch(error => sendResponse({ bridgeError: String(error?.message || error) }));
    return true;
  }
  if (message?.type === "START_POLL") {
    pollLoop();
    sendResponse({ ok: true });
    return true;
  }
  return false;
});

pollLoop();
