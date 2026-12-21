const LOCAL = "http://127.0.0.1:8765";
const API = "https://cbsapi.tkgm.gov.tr/megsiswebapi.v8.1/api";
let pollRunning = false;
let bearerToken = "";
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
  if (!bearerToken) {
    await localFetch("/sonuc", { method: "POST", body: JSON.stringify({
      jobId: job.jobId,
      result: { ok: false, error: "Yetkili TKGM isteği henüz yakalanmadı. TKGM sekmesini yenileyin, oturum açın ve TKGM ekranından bir parsel sorgulayın." }
    })});
    return;
  }
  const mahalleId = String(job.mahalleId ?? "").trim();
  const ada = String(job.ada ?? "").trim() || "0";
  const parsel = String(job.parsel ?? "").trim();
  if (!/^\d+$/.test(mahalleId) || !/^\d+$/.test(ada) || !/^\d+$/.test(parsel)) {
    await localFetch("/sonuc", { method: "POST", body: JSON.stringify({
      jobId: job.jobId, result: { ok: false, error: "Mahalle ID, ada ve parsel sayısal olmalıdır." }
    })});
    return;
  }
  const url = API + "/parsel/" + encodeURIComponent(mahalleId) + "/" + encodeURIComponent(ada) + "/" + encodeURIComponent(parsel);
  try {
    const response = await fetch(url, {
      method: "GET",
      headers: {
        "Accept": "application/json, text/plain, */*",
        "Authorization": "Bearer " + bearerToken
      },
      credentials: "include",
      cache: "no-store"
    });
    const raw = await response.text();
    let data;
    try { data = JSON.parse(raw); } catch (_) { data = raw; }
    await localFetch("/sonuc", { method: "POST", body: JSON.stringify({
      jobId: job.jobId,
      result: response.ok
        ? { ok: true, status: response.status, data }
        : { ok: false, status: response.status, error: typeof data === "string" ? data : JSON.stringify(data) }
    })});
  } catch (error) {
    await localFetch("/sonuc", { method: "POST", body: JSON.stringify({
      jobId: job.jobId,
      result: { ok: false, error: "Chrome eklentisinin TKGM API isteği başarısız: " + String(error && error.message || error) }
    })});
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
  if (message?.type === "TKGM_AUTH_TOKEN" && typeof message.token === "string") {
    bearerToken = message.token;
    chrome.storage.session.set({ authReady: true, authTabId: sender.tab?.id || null });
    sendResponse({ ok: true });
    return;
  }
  if (message?.type === "TKGM_AUTH_READY") {
    chrome.storage.session.set({ authReady: true, authTabId: sender.tab?.id || null });
    return;
  }
  if (message?.type === "GET_BRIDGE_STATUS") {
    chrome.storage.session.get(["authReady", "authTabId"]).then(data => sendResponse({
      ...data, tokenReady: Boolean(bearerToken)
    }));
    return true;
  }
  if (message?.type === "START_POLL") {
    pollLoop();
    sendResponse({ ok: true });
    return true;
  }
});
pollLoop();