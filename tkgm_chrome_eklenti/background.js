const LOCAL = "http://127.0.0.1:8765";
let pollRunning = false;
const requestTabs = new Map();

async function localFetch(path, options = {}) {
  const response = await fetch(LOCAL + path, {
    cache: "no-store",
    ...options,
    headers: { "Content-Type": "application/json", ...(options.headers || {}) }
  });
  if (!response.ok) throw new Error("Yerel köprü HTTP " + response.status);
  return response.json();
}

async function findTkgmTab() {
  const tabs = await chrome.tabs.query({ url: "https://parselsorgu.tkgm.gov.tr/*" });
  return tabs.find(t => Number.isInteger(t.id)) || null;
}

async function deliver(job) {
  const tab = await findTkgmTab();
  if (!tab) {
    await localFetch("/sonuc", {
      method: "POST",
      body: JSON.stringify({ jobId: job.jobId, result: { ok: false, error: "Açık TKGM sekmesi bulunamadı. Chrome'da parselsorgu.tkgm.gov.tr sayfasını açın." } })
    });
    return;
  }
  const requestId = crypto.randomUUID();
  requestTabs.set(requestId, job.jobId);
  try {
    await chrome.tabs.sendMessage(tab.id, {
      type: "RUN_TKGM_QUERY",
      requestId,
      job
    });
  } catch (error) {
    requestTabs.delete(requestId);
    await localFetch("/sonuc", {
      method: "POST",
      body: JSON.stringify({ jobId: job.jobId, result: { ok: false, error: "TKGM sekmesine ulaşılamadı. Sayfayı yenileyip tekrar deneyin: " + String(error) } })
    });
  }
}

async function pollLoop() {
  if (pollRunning) return;
  pollRunning = true;
  while (true) {
    try {
      const data = await localFetch("/bekleyen?wait=20");
      if (data && data.job) await deliver(data.job);
    } catch (_) {
      await new Promise(resolve => setTimeout(resolve, 2500));
    }
  }
}

chrome.runtime.onInstalled.addListener(() => { pollLoop(); });
chrome.runtime.onStartup.addListener(() => { pollLoop(); });
chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (message?.type === "TKGM_AUTH_READY") {
    chrome.storage.session.set({ authReady: true, authTabId: sender.tab?.id || null });
  }
  if (message?.type === "TKGM_QUERY_RESULT") {
    const jobId = requestTabs.get(message.requestId);
    if (jobId) {
      requestTabs.delete(message.requestId);
      localFetch("/sonuc", {
        method: "POST",
        body: JSON.stringify({ jobId, result: message.result })
      }).catch(() => {});
    }
  }
  if (message?.type === "GET_BRIDGE_STATUS") {
    chrome.storage.session.get(["authReady", "authTabId"]).then(sendResponse);
    return true;
  }
  if (message?.type === "START_POLL") {
    pollLoop();
    sendResponse({ ok: true });
  }
  return true;
});

pollLoop();