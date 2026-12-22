async function refresh() {
  const box = document.getElementById("status");
  try {
    const tabs = await chrome.tabs.query({ url: "https://parselsorgu.tkgm.gov.tr/*" });
    const status = await chrome.runtime.sendMessage({ type: "GET_BRIDGE_STATUS" });
    if (status?.bridgeError) throw new Error(status.bridgeError);
    const localData = status?.local;
    if (!localData?.ok) throw new Error("Python köprüsü yanıt vermiyor.");
    const lines = [
      "TKGM sekmesi: " + (tabs.length ? "bulundu" : "bulunamadı"),
      "Yetkili oturum isteği: " + (status?.authReady ? "algılandı" : "henüz algılanmadı"),
      "Python köprüsü: bağlı"
    ];
    box.textContent = lines.join("\n");
    box.style.whiteSpace = "pre-line";
  } catch (error) {
    box.textContent = "Python köprüsüne erişilemiyor.\n" + String(error?.message || error);
  }
}
document.getElementById("refresh").addEventListener("click", refresh);
chrome.runtime.sendMessage({ type: "START_POLL" }).catch(() => {});
refresh();
