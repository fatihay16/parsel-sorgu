const LOCAL = "http://127.0.0.1:8765";
const API = "https://cbsapi.tkgm.gov.tr/megsiswebapi.v8.1/api/parsel/";
let pollRunning = false;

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
  try {
    const { tkgmBearer } = await chrome.storage.session.get("tkgmBearer");
    if (!tkgmBearer) {
      await finish(job.jobId, { ok: false, error: "TKGM yetki anahtarı henüz alınmadı. TKGM sekmesini yenileyip girişli oturumu açın." });
      return;
    }

    const mahalleId = String(job.mahalleId ?? "").trim();
    const ada = String(job.ada ?? "").trim() || "0";
    const parsel = String(job.parsel ?? "").trim();
    if (!/^\\d+$/.test(mahalleId) || !/^\\d+$/.test(ada) || !/^\\d+$/.test(parsel)) {
      await finish(job.jobId, { ok: false, error: "Mahalle ID, ada ve parsel sayısal olmalıdır." });
      return;
    }

    const url = API + encodeURIComponent(mahalleId) + "/" + encodeURIComponent(ada) + "/" + encodeURIComponent(parsel);
    const response = await fetch(url, {
      method: "GET",
      headers: {
        "Accept": "application/json, text/plain, */*",
        "Authorization": "Bearer " + tkgmBearer
      },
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
      error: "TKGM isteği başarısız: " + String(error?.message || error)
    }).catch(() => {});
  }
}

async function pollLoop() {
  if (pollRunning) return;
  pollRunning = true;
  while (true) {
    try {
      await chrome.runtime.getPlatformInfo();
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
    chrome.storage.session.set({ tkgmBearer: message.bearer, authReady: true, authTabId: sender.tab?.id || null });
    sendResponse?.({ ok: true });
    return true;
  }
  if (message?.type === "GET_BRIDGE_STATUS") {
    chrome.storage.session.get(["authReady", "authTabId"]).then(sendResponse);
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
