const TARGET_DASHBOARD_URL = "https://dip.bps.go.id/dashboard/skprt2027";

async function checkSession() {
  const statusEl = document.getElementById("sessStatus");
  const userEl = document.getElementById("sessUser");
  const expEl = document.getElementById("sessExp");

  try {
    const res = await fetch("https://dip.bps.go.id/api/me/session", {
      credentials: "include",
      headers: { Accept: "application/json" }
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json();
    if (data?.active) {
      statusEl.textContent = "Aktif";
      statusEl.className = "val ok";
      userEl.textContent = String(data.userId ?? "-");
      if (data.expiresAt) {
        const diffMs = new Date(data.expiresAt).getTime() - Date.now();
        const mins = Math.max(0, Math.floor(diffMs / 60000));
        const hrs = Math.floor(mins / 60);
        const remM = mins % 60;
        expEl.textContent = `${hrs}j ${remM}m lagi`;
      }
    } else {
      statusEl.textContent = "Tidak Aktif";
      statusEl.className = "val err";
    }
  } catch {
    statusEl.textContent = "Belum Login / Offline";
    statusEl.className = "val err";
  }
}

async function initPopup() {
  checkSession();

  const btnToggle = document.getElementById("btnToggle");
  const btnOpenDash = document.getElementById("btnOpenDash");
  const hintText = document.getElementById("hintText");

  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  const isDipDashboard = Boolean(tab?.url && tab.url.startsWith("https://dip.bps.go.id/dashboard/"));

  if (isDipDashboard) {
    btnToggle.style.display = "block";
    btnOpenDash.style.display = "none";
    btnToggle.addEventListener("click", async () => {
      try {
        await chrome.tabs.sendMessage(tab.id, { type: "TOGGLE_DRAWER" });
        window.close();
      } catch {
        hintText.textContent = "Panel belum siap di tab ini. Coba muat ulang (F5) halaman dashboard.";
      }
    });
  } else {
    btnToggle.style.display = "none";
    btnOpenDash.style.display = "block";
    hintText.textContent = "Buka halaman Dashboard SPKRT 2027 terlebih dahulu untuk menjalankan bulk export dan monitoring.";
    btnOpenDash.addEventListener("click", async () => {
      await chrome.tabs.create({ url: TARGET_DASHBOARD_URL });
      window.close();
    });
  }
}

initPopup();
