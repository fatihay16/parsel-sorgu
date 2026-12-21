async function refresh() {
  const box = document.getElementById("status");
  try {
    const tabs = await chrome.tabs.query({ url: "https://parselsorgu.tkgm.gov.tr/*" });
    const status = await chrome.runtime.sendMessage({ type: "GET_BRIDGE_STATUS" });
    const local = await fetch("http://127.0.0.1:8765/durum", { cache: "no-store" });
    const localData = await local.json();
    const lines = [
      "TKGM sekmesi: " + (tabs.length ? "bulundu" : "bulunamadı"),
      "Yetkili oturum isteği: " + (status?.authReady ? "algılandı" : "henüz algılanmadı"),
      "Python köprüsü: " + (localData.ok ? "bağlı" : "yanıt vermiyor")
    ];
    box.textContent = lines.join("\n");
    box.style.whiteSpace = "pre-line";
  } catch (error) {
    box.textContent = "Python köprüsüne erişilemiyor. Önce Python uygulamasında köprü sunucusunu başlatın.\n" + String(error);
  }
}
document.getElementById("refresh").addEventListener("click", refresh);
chrome.runtime.sendMessage({ type: "START_POLL" }).catch(() => {});
refresh();