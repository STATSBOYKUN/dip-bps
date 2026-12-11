import { FasihApiClient } from "./lib/fasih-client.js";

const TARGET_DASHBOARD_URL = "https://dip.bps.go.id/dashboard/skprt2027";
const TARGET_FASIH_URL = "https://fasih-sm.bps.go.id/app/";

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

async function checkFasihSession() {
  const statusEl = document.getElementById("fasihStatus");
  const userEl = document.getElementById("fasihUser");
  const btnOpenFasih = document.getElementById("btnOpenFasih");

  const fasihApi = new FasihApiClient();
  try {
    const res = await fasihApi.checkSession();
    if (res?.active) {
      statusEl.textContent = "Aktif";
      statusEl.className = "val ok";
      userEl.textContent = res.user?.fullname || res.user?.username || res.user?.email || "-";
      btnOpenFasih.style.display = "none";
    } else {
      statusEl.textContent = "Belum Login";
      statusEl.className = "val err";
      userEl.textContent = "-";
      btnOpenFasih.style.display = "block";
    }
  } catch {
    statusEl.textContent = "Tidak Terhubung";
    statusEl.className = "val err";
    btnOpenFasih.style.display = "block";
  }
}

async function initPopup() {
  checkSession();
  checkFasihSession();

  const btnToggle = document.getElementById("btnToggle");
  const btnOpenDash = document.getElementById("btnOpenDash");
  const btnOpenFasih = document.getElementById("btnOpenFasih");
  const hintText = document.getElementById("hintText");

  btnOpenFasih?.addEventListener("click", async () => {
    await chrome.tabs.create({ url: TARGET_FASIH_URL });
    window.close();
  });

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
