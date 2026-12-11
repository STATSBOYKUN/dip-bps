import drawerCss from "./styles/drawer.css";
import { ICONS } from "./lib/icons.js";
import { DipApiClient, QueueRunner } from "./lib/api-client.js";
import { FasihApiClient } from "./lib/fasih-client.js";
import {
  FASIH_METRIC_COLUMNS,
  FASIH_STATUS_LABELS,
  attachFasihCountsToRow,
  autoSelectSurveysAndPeriods,
  crawlFasihTargets,
  detectFasihMismatches,
  extractDipDomainContext,
  filterFasihRecords
} from "./lib/fasih-crawler.js";
import {
  LEVEL_ORDER,
  LEVEL_LABELS,
  SchemaDiscoverer,
  formatReadableTableTitle,
  getSupportedLevels,
  resolveInitialFilterValues
} from "./lib/schema-discoverer.js";
import {
  crawlDrilldownTable,
  crawlPaginatedTable,
  filterExplorerRows
} from "./lib/crawler.js";
import { packageExportResults, sanitizeFilename } from "./lib/excel-builder.js";
import {
  attachOfficersToRow,
  buildAllocationTemplateBytes,
  parseAllocationWorkbook
} from "./lib/officer-allocation.js";

const PAGE_CHANNEL = "SPKRT_EXT_PAGE_EVENT";
const STORAGE_KEY = "spkrt2027_ext_state_v1";

const DEFAULT_SETTINGS = {
  concurrency: 3,
  delayMs: 100,
  maxRetries: 3,
  pageSize: 200,
  includePercentages: true,
  includeTotals: true,
  includeInfoSheet: true,
  skipEmpty: true,
  fasihConcurrency: 2,
  fasihDelayMs: 250,
  fasihFilterTargetType: "ALL",
  fasihResolveOfficers: true
};

const TOUR_STEPS = [
  {
    tab: "export",
    selector: "#tourSourceCard",
    title: "Tab & Tabel",
    text: "Pilih tab SPKRT 2027 lalu centang satu atau beberapa tabel yang ingin diunduh sekaligus."
  },
  {
    tab: "export",
    selector: "#tourFilterCard",
    title: "Filter Data",
    text: "Filter tersinkron dari halaman. Klik Sinkron bila Anda baru mengubah pilihan wilayah atau triwulan di web."
  },
  {
    tab: "export",
    selector: "#tourFasihCard",
    title: "Koneksi FASIH-SM",
    text: "Aktifkan untuk menarik status Open, Draft, Submit, dan Reject dari fasih-sm.bps.go.id serta menggabungkannya ke rekap wilayah & Daftar FASIH."
  },
  {
    tab: "export",
    selector: "#tourAllocCard",
    title: "Alokasi Petugas",
    text: "Unduh template, isi kolom PML dan PCL per ID SLS, lalu unggah agar sheet Progres PCL dan Progres PML terbentuk otomatis."
  },
  {
    tab: "export",
    selector: "#tourOutputCard",
    title: "Level & Format File",
    text: "Centang level dari Provinsi hingga SLS, sertakan daftar rumah tangga bila perlu, lalu pilih format .xlsx atau .zip."
  },
  {
    tab: "monitor",
    selector: "#tourMonitorCard",
    title: "Cari & Monitor Petugas",
    text: "Muat data untuk memfilter wilayah belum selesai, status Reject/Draft/Open dari FASIH-SM, serta progres per PML dan PCL."
  },
  {
    tab: "presets",
    selector: "#tourPresetCard",
    title: "Preset 1-Klik",
    text: "Simpan susunan tabel, level, dan koneksi FASIH-SM yang rutin dipakai agar unduhan berikutnya cukup satu klik."
  },
  {
    tab: "settings",
    selector: "#tourSettingsNoticeCard",
    title: "Catatan Penggunaan Wajar",
    text: "Perhatikan imbauan penggunaan wajar agar penarikan data DIP dan FASIH-SM tetap lancar serta terhindar dari pembatasan akses sementara."
  },
  {
    tab: "settings",
    selector: "#tourSettingsSpeedCard",
    title: "Kecepatan & Sumber Data",
    text: "Atur Concurrency, Jeda Request, Max Retry, Page Size, Filter Target Assignment FASIH-SM, dan pelengkapan nama petugas otomatis di sini."
  }
];

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function getProjectTypeFromUrl() {
  const m = window.location.pathname.match(/^\/dashboard\/([^/?#]+)/);
  return m ? decodeURIComponent(m[1]) : "skprt2027";
}

function triggerFileDownload(bytes, mimeType, filename) {
  const blob = new Blob([bytes], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 15000);
}

function formatDurationLeft(expiresAt) {
  if (!expiresAt) return "";
  const ms = new Date(expiresAt).getTime() - Date.now();
  if (Number.isNaN(ms)) return "";
  if (ms <= 0) return "Habis";
  const mins = Math.floor(ms / 60000);
  const h = Math.floor(mins / 60);
  const m = mins % 60;
  return h > 0 ? `${h}j ${m}m` : `${m}m`;
}

async function loadStorageState() {
  try {
    const res = await chrome.storage.local.get(STORAGE_KEY);
    const data = res?.[STORAGE_KEY] || {};
    return {
      settings: { ...DEFAULT_SETTINGS, ...(data.settings || {}) },
      presets: Array.isArray(data.presets) ? data.presets : [],
      history: Array.isArray(data.history) ? data.history : [],
      allocation: data.allocation || null
    };
  } catch {
    return { settings: { ...DEFAULT_SETTINGS }, presets: [], history: [], allocation: null };
  }
}

async function saveStorageState(patch) {
  try {
    const current = await loadStorageState();
    const next = { ...current, ...patch };
    await chrome.storage.local.set({ [STORAGE_KEY]: next });
  } catch {
    // Ignore storage quota or context invalidated errors
  }
}

export class SpkrtExtensionApp {
  constructor({ apiClient = null, fasihApiClient = null, initialBundle = null, autoInit = true } = {}) {
    this.projectType = getProjectTypeFromUrl();
    this.api = apiClient || new DipApiClient({ baseUrl: window.location.origin });
    this.fasihApi = fasihApiClient || new FasihApiClient();
    this.discoverer = new SchemaDiscoverer(this.api, this.projectType);

    this.state = {
      isOpen: false,
      isWide: false,
      activeTab: "export",
      loadingMeta: false,
      metaError: null,
      session: null,
      fasihSession: null,
      fasihLoadingMeta: false,
      fasihMetaError: null,
      fasihSurveys: [],
      fasihPeriodsBySurvey: {},
      fasihSelectedTargets: [],
      fasihUserCustomized: false,
      includeFasih: false,
      fasihCache: null,
      layouts: initialBundle ? [initialBundle.layout] : [],
      selectedSlug: initialBundle?.layout?.slug || null,
      observedSlug: initialBundle?.layout?.slug || null,
      lastClickedSlotId: null,
      observedFilters: {},
      bundle: initialBundle,
      filterValues: {},
      optionsByField: {},
      selectedTableIds: new Set(initialBundle?.tables?.[0] ? [initialBundle.tables[0].id] : []),
      selectedLevels: ["kabupaten", "kecamatan", "desa", "sls"],
      includeRowDetail: false,
      outputMode: "single_xlsx",
      settings: { ...DEFAULT_SETTINGS },
      presets: [],
      history: [],
      allocation: null,
      allocStatusMsg: null,
      isRunning: false,
      isPaused: false,
      runner: null,
      progress: { requestsDone: 0, requestsQueued: 0, rowsCollected: 0, label: "" },
      logs: [],
      explorerMode: "wilayah",
      explorerTableId: initialBundle?.tables?.[0]?.id || null,
      explorerLevelFilter: "sls",
      explorerStatusFilter: "all",
      explorerFasihStatusFilter: "all",
      explorerFasihTargetFilter: "all",
      explorerFasihSurveyFilter: "",
      explorerPmlFilter: "",
      explorerPclFilter: "",
      explorerSearch: "",
      explorerRowsByLevel: null,
      explorerPaginatedRows: null,
      explorerFasihAttached: false,
      explorerLoading: false,
      explorerError: null,
      tourIndex: -1
    };

    this.hostEl = null;
    this.shadow = null;
    this.els = {};

    if (autoInit) {
      this.init();
    }
  }

  async init() {
    if (document.getElementById("spkrt-ext-root")) return;
    const saved = await loadStorageState();
    this.state.settings = saved.settings;
    this.state.presets = saved.presets;
    this.state.history = saved.history;
    this.state.allocation = saved.allocation;

    this.mountShadowDom();
    this.bindPageHookMessages();
    this.bindChromeMessages();
    this.observeDetailModals();

    await Promise.all([this.refreshSession(), this.refreshFasihSession()]);
  }

  mountShadowDom() {
    this.hostEl = document.createElement("div");
    this.hostEl.id = "spkrt-ext-root";
    this.shadow = this.hostEl.attachShadow({ mode: "open" });

    const styleEl = document.createElement("style");
    styleEl.textContent = drawerCss;
    this.shadow.appendChild(styleEl);

    const wrapper = document.createElement("div");
    wrapper.innerHTML = `
      <button type="button" class="spkrt-launcher" id="launcherBtn" title="Buka SPKRT Bulk Excel">
        <span class="badge-dot" id="launcherDot"></span>
        ${ICONS.spreadsheet(15)}
        <span>SPKRT Bulk Excel</span>
      </button>

      <div class="spkrt-backdrop" id="backdrop"></div>

      <aside class="spkrt-drawer" id="drawer" aria-label="SPKRT 2027 Bulk Excel">
        <header class="drawer-header">
          <div class="header-title-wrap">
            <div class="header-title">SPKRT 2027</div>
            <div class="header-sub" id="headerSub">Bulk Excel &amp; Monitoring</div>
          </div>
          <div class="header-actions">
            <button type="button" class="session-pill" id="sessionPill" title="Status sesi DIP — klik untuk periksa ulang">
              <span class="dot"></span>
              <span id="sessionText">DIP</span>
            </button>
            <button type="button" class="session-pill err" id="fasihPill" title="Status sesi FASIH-SM — klik untuk cek atau login">
              <span class="dot"></span>
              <span id="fasihSessionText">FASIH</span>
            </button>
            <button type="button" class="icon-btn" id="expandBtn" title="Perlebar panel">
              ${ICONS.expand(14)}
            </button>
            <button type="button" class="icon-btn" id="tourBtn" title="Panduan interaktif">
              ${ICONS.help(14)}
              <span>Tour</span>
            </button>
            <button type="button" class="icon-btn" id="closeBtn" title="Tutup">
              ${ICONS.close(15)}
            </button>
          </div>
        </header>

        <nav class="nav-tabs" id="navTabs">
          <button type="button" class="nav-tab active" data-tab="export">${ICONS.download(13)}<span>Export</span></button>
          <button type="button" class="nav-tab" data-tab="monitor">${ICONS.search(13)}<span>Monitor</span></button>
          <button type="button" class="nav-tab" data-tab="presets">${ICONS.bookmark(13)}<span>Preset</span></button>
          <button type="button" class="nav-tab" data-tab="settings">${ICONS.sliders(13)}<span>Setelan</span></button>
        </nav>

        <main class="drawer-body" id="drawerBody"></main>
      </aside>

      <div class="tour-layer" id="tourLayer">
        <div class="tour-spotlight" id="tourSpotlight"></div>
        <div class="tour-popover" id="tourPopover"></div>
      </div>
    `;

    this.shadow.appendChild(wrapper);
    (document.body || document.documentElement).appendChild(this.hostEl);

    this.els.launcherBtn = this.shadow.getElementById("launcherBtn");
    this.els.launcherDot = this.shadow.getElementById("launcherDot");
    this.els.backdrop = this.shadow.getElementById("backdrop");
    this.els.drawer = this.shadow.getElementById("drawer");
    this.els.sessionPill = this.shadow.getElementById("sessionPill");
    this.els.sessionText = this.shadow.getElementById("sessionText");
    this.els.fasihPill = this.shadow.getElementById("fasihPill");
    this.els.fasihSessionText = this.shadow.getElementById("fasihSessionText");
    this.els.expandBtn = this.shadow.getElementById("expandBtn");
    this.els.tourBtn = this.shadow.getElementById("tourBtn");
    this.els.closeBtn = this.shadow.getElementById("closeBtn");
    this.els.navTabs = this.shadow.getElementById("navTabs");
    this.els.drawerBody = this.shadow.getElementById("drawerBody");
    this.els.tourLayer = this.shadow.getElementById("tourLayer");
    this.els.tourSpotlight = this.shadow.getElementById("tourSpotlight");
    this.els.tourPopover = this.shadow.getElementById("tourPopover");

    this.els.launcherBtn.addEventListener("click", () => this.toggleDrawer(true));
    this.els.backdrop.addEventListener("click", () => this.toggleDrawer(false));
    this.els.closeBtn.addEventListener("click", () => this.toggleDrawer(false));
    this.els.sessionPill.addEventListener("click", () => this.refreshSession());
    this.els.fasihPill.addEventListener("click", async () => {
      const s = await this.refreshFasihSession();
      if (!s?.active) {
        await this.fasihApi.openLoginTab();
      } else if (this.state.fasihSurveys.length === 0) {
        await this.loadFasihSurveysAndAutoMatch(true);
      }
    });
    this.els.expandBtn.addEventListener("click", () => this.toggleDrawerWidth());
    this.els.tourBtn.addEventListener("click", () => this.startTour(0));

    this.els.navTabs.querySelectorAll(".nav-tab").forEach((btn) => {
      btn.addEventListener("click", () => this.switchTab(btn.dataset.tab));
    });
  }

  switchTab(tabName) {
    this.state.activeTab = tabName;
    this.els.navTabs.querySelectorAll(".nav-tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === tabName));
    this.renderActiveTab();
  }

  toggleDrawerWidth(forceWide = null) {
    this.state.isWide = forceWide !== null ? Boolean(forceWide) : !this.state.isWide;
    this.els.drawer.classList.toggle("wide", this.state.isWide);
    this.els.expandBtn.innerHTML = this.state.isWide ? ICONS.shrink(14) : ICONS.expand(14);
    this.els.expandBtn.title = this.state.isWide ? "Kecilkan panel" : "Perlebar panel";
  }

  bindPageHookMessages() {
    window.addEventListener("message", (event) => {
      if (event.source !== window || event.data?.source !== PAGE_CHANNEL) return;
      const { type, payload } = event.data;
      if (type === "layout_changed" && payload?.slug) {
        const prevObserved = this.state.observedSlug;
        this.state.observedSlug = payload.slug;
        if (this.state.isOpen && (!this.state.selectedSlug || this.state.selectedSlug === prevObserved)) {
          this.selectLayout(payload.slug, false);
        }
      } else if (type === "filters_observed" && Array.isArray(payload?.filters)) {
        for (const f of payload.filters) {
          if (!f?.field || f.field === "wilayah_level" || f.field === "tema") continue;
          this.state.observedFilters[f.field] = f.value;
        }
      } else if (type === "widget_clicked" && payload?.slotId) {
        this.state.lastClickedSlotId = payload.slotId;
      }
    });
  }

  bindChromeMessages() {
    chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
      if (msg?.type === "TOGGLE_DRAWER") {
        this.toggleDrawer(!this.state.isOpen);
        sendResponse({ ok: true, isOpen: this.state.isOpen });
      }
      return false;
    });
  }

  observeDetailModals() {
    const observer = new MutationObserver(() => this.tryInjectModalButton());
    observer.observe(document.body || document.documentElement, { childList: true, subtree: true });
  }

  tryInjectModalButton() {
    const dialogs = document.querySelectorAll('[role="dialog"]');
    for (const dlg of dialogs) {
      if (dlg.querySelector('[data-spkrt-ext-modal-btn="1"]')) continue;
      const buttons = [...dlg.querySelectorAll("button")];
      const downloadLikeBtn = buttons.find((b) => /unduh|download|excel|xlsx/i.test(b.textContent || b.title || b.ariaLabel || ""));
      const closeLikeBtn = buttons.find((b) => /tutup|close/i.test(b.ariaLabel || b.title || "") || b.querySelector("svg"));
      const anchor = downloadLikeBtn || closeLikeBtn;
      if (!anchor || !anchor.parentElement) continue;

      const btn = document.createElement("button");
      btn.type = "button";
      btn.setAttribute("data-spkrt-ext-modal-btn", "1");
      btn.innerHTML = `${ICONS.spreadsheet(13)}<span>Bulk Excel</span>`;
      btn.style.cssText =
        "display:inline-flex;align-items:center;gap:5px;padding:5px 10px;margin:0 6px;border-radius:7px;" +
        "background:#9a7300;color:#fff;font-size:12px;font-weight:600;border:none;cursor:pointer;" +
        "box-shadow:0 1px 3px rgba(0,0,0,0.18);z-index:10;";
      btn.addEventListener("mouseenter", () => {
        btn.style.background = "#805f00";
      });
      btn.addEventListener("mouseleave", () => {
        btn.style.background = "#9a7300";
      });
      btn.addEventListener("click", (e) => {
        e.preventDefault();
        e.stopPropagation();
        this.openForActiveModal(dlg);
      });

      anchor.parentElement.insertBefore(btn, anchor);
    }
  }

  async openForActiveModal(dialogEl) {
    this.switchTab("export");
    await this.toggleDrawer(true);

    if (!this.state.bundle) return;
    let matched = [];

    if (this.state.lastClickedSlotId && this.state.bundle.tablesBySlot.has(this.state.lastClickedSlotId)) {
      matched = this.state.bundle.tablesBySlot.get(this.state.lastClickedSlotId);
    }
    if (matched.length === 0) {
      const txt = (dialogEl.textContent || "").toLowerCase();
      matched = this.state.bundle.tables.filter((t) => txt.includes(t.title.toLowerCase().slice(0, 24)));
    }
    if (matched.length > 0) {
      this.state.selectedTableIds = new Set(matched.map((t) => t.id));
      this.renderActiveTab();
    }
  }

  async toggleDrawer(open) {
    this.state.isOpen = Boolean(open);
    this.els.drawer.classList.toggle("open", this.state.isOpen);
    this.els.backdrop.classList.toggle("open", this.state.isOpen);
    if (!this.state.isOpen) {
      this.endTour();
      return;
    }
    if (this.state.layouts.length === 0 && !this.state.loadingMeta) {
      await this.loadInitialMetadata();
    } else {
      this.renderActiveTab();
    }
  }

  async refreshSession() {
    try {
      const s = await this.api.getSession();
      this.state.session = s;
      if (s?.active) {
        this.els.sessionText.textContent = "DIP";
        const minsLeft = s.expiresAt ? (new Date(s.expiresAt).getTime() - Date.now()) / 60000 : 999;
        this.els.sessionPill.className = minsLeft < 20 ? "session-pill warn" : "session-pill";
        this.els.sessionPill.title = minsLeft < 20 ? "Sesi DIP hampir habis — klik untuk periksa ulang" : "Sesi DIP aktif — klik untuk periksa ulang";
      } else {
        this.els.sessionText.textContent = "DIP";
        this.els.sessionPill.className = "session-pill err";
        this.els.sessionPill.title = "Sesi DIP berakhir — silakan muat ulang halaman";
      }
    } catch {
      this.state.session = null;
      this.els.sessionText.textContent = "DIP";
      this.els.sessionPill.className = "session-pill err";
      this.els.sessionPill.title = "Sesi DIP tidak terhubung";
    }
    if (this.state.isOpen && this.state.activeTab === "settings") {
      this.renderActiveTab();
    }
  }

  async refreshFasihSession() {
    try {
      const s = await this.fasihApi.checkSession();
      this.state.fasihSession = s;
      if (s?.active) {
        this.els.fasihSessionText.textContent = "FASIH";
        this.els.fasihPill.className = "session-pill";
        this.els.fasihPill.title = "Sesi FASIH-SM aktif — klik untuk cek ulang";
      } else {
        this.els.fasihSessionText.textContent = "FASIH";
        this.els.fasihPill.className = "session-pill err";
        this.els.fasihPill.title = "Sesi FASIH-SM belum login — klik untuk login";
      }
      return s;
    } catch (err) {
      this.state.fasihSession = { active: false, error: err?.message || "Offline" };
      this.els.fasihSessionText.textContent = "FASIH";
      this.els.fasihPill.className = "session-pill err";
      this.els.fasihPill.title = "Sesi FASIH-SM belum login — klik untuk login";
      return this.state.fasihSession;
    } finally {
      if (this.state.isOpen && (this.state.activeTab === "export" || this.state.activeTab === "settings" || this.state.activeTab === "monitor")) {
        this.renderActiveTab();
      }
    }
  }

  getDipContext() {
    return extractDipDomainContext({
      projectType: this.projectType,
      layout: this.state.bundle?.layout,
      filterValues: this.state.filterValues
    });
  }

  getResolvedFasihTargets() {
    const byId = new Map((this.state.fasihSurveys || []).map((s) => [s.id, s]));
    return (this.state.fasihSelectedTargets || [])
      .map((item) => {
        const survey = byId.get(item.surveyId) || null;
        const periods = this.state.fasihPeriodsBySurvey[item.surveyId] || [];
        const period = periods.find((p) => p.id === item.periodId) || periods[0] || null;
        return {
          surveyId: item.surveyId,
          survey,
          periodId: period?.id || item.periodId || "",
          period
        };
      })
      .filter((t) => Boolean(t.survey));
  }

  getFasihMismatches() {
    if (!this.state.includeFasih && this.state.explorerMode !== "fasih") return [];
    return detectFasihMismatches({
      selectedTargets: this.getResolvedFasihTargets(),
      dipContext: this.getDipContext(),
      userInfo: this.state.fasihSession?.user || null,
      filterValues: this.state.filterValues
    });
  }

  async ensureFasihPeriodsLoaded(surveyId, force = false) {
    if (!surveyId) return [];
    if (!force && Array.isArray(this.state.fasihPeriodsBySurvey[surveyId])) {
      return this.state.fasihPeriodsBySurvey[surveyId];
    }
    const res = await this.fasihApi.getSurveyPeriodsMy(surveyId);
    const periods = Array.isArray(res?.data) ? res.data : Array.isArray(res) ? res : [];
    this.state.fasihPeriodsBySurvey[surveyId] = periods;
    return periods;
  }

  async loadFasihSurveysAndAutoMatch(force = false) {
    if (this.state.fasihLoadingMeta) return;
    if (!this.state.fasihSession?.active) {
      const s = await this.refreshFasihSession();
      if (!s?.active) return;
    }

    this.state.fasihLoadingMeta = true;
    this.state.fasihMetaError = null;
    if (this.state.isOpen) this.renderActiveTab();

    try {
      if (force) {
        this.state.fasihSurveys = [];
        this.state.fasihPeriodsBySurvey = {};
      }
      if (this.state.fasihSurveys.length === 0 || force) {
        const res = await this.fasihApi.getSurveysDatatable({ pageNumber: 0, pageSize: 50 });
        const list = res?.data?.content || res?.content || [];
        const dipCtx = this.getDipContext();
        const scoreSurvey = (s) => {
          const hay = `${s.name || ""} ${s.description || ""}`;
          const fam = dipCtx.familyPatterns?.some((re) => re.test(hay)) ? 100 : 0;
          const act = s.isActive !== false ? 10 : 0;
          return fam + act;
        };
        this.state.fasihSurveys = [...list].sort((a, b) => scoreSurvey(b) - scoreSurvey(a));
      }

      const dipCtx = this.getDipContext();
      const candidates = this.state.fasihSurveys.filter((s) => {
        const hay = `${s.name || ""} ${s.description || ""}`;
        return !dipCtx.familyPatterns?.length || dipCtx.familyPatterns.some((re) => re.test(hay));
      });
      const toFetchPeriods = (candidates.length > 0 ? candidates : this.state.fasihSurveys).slice(0, 6);
      for (const s of toFetchPeriods) {
        await this.ensureFasihPeriodsLoaded(s.id, force);
      }

      if (!this.state.fasihUserCustomized || this.state.fasihSelectedTargets.length === 0) {
        const auto = autoSelectSurveysAndPeriods({
          surveys: this.state.fasihSurveys,
          periodsBySurveyId: this.state.fasihPeriodsBySurvey,
          dipContext: dipCtx
        });
        this.state.fasihSelectedTargets = auto.map((a) => ({ surveyId: a.surveyId, periodId: a.periodId }));
      }
    } catch (err) {
      this.state.fasihMetaError = err?.message || "Gagal memuat daftar survei FASIH-SM.";
      if (err?.authRequired) {
        await this.refreshFasihSession();
      }
    } finally {
      this.state.fasihLoadingMeta = false;
      if (this.state.isOpen) this.renderActiveTab();
    }
  }

  buildFasihCacheKey(targets) {
    const tKey = (targets || [])
      .map((t) => `${t.surveyId}:${t.periodId}`)
      .sort()
      .join(",");
    const prov = JSON.stringify(this.state.filterValues?.kode_prov || []);
    const kab = JSON.stringify(this.state.filterValues?.kode_kab || []);
    return `${tKey}|${prov}|${kab}|${this.state.settings.fasihFilterTargetType}|${this.state.settings.fasihResolveOfficers}`;
  }

  async ensureFasihData({ forceRefresh = false, onProgress = null, updateActiveRunner = false } = {}) {
    if (!this.state.fasihSession?.active) {
      const s = await this.refreshFasihSession();
      if (!s?.active) {
        throw new Error("Sesi FASIH-SM belum login. Klik tombol Login FASIH-SM terlebih dahulu.");
      }
    }
    if (this.state.fasihSurveys.length === 0) {
      await this.loadFasihSurveysAndAutoMatch(false);
    }

    const targets = this.getResolvedFasihTargets().filter((t) => t.survey && t.period?.id);
    if (targets.length === 0) {
      throw new Error("Pilih minimal satu survei & periode FASIH-SM terlebih dahulu.");
    }

    const key = this.buildFasihCacheKey(targets);
    const mismatches = this.getFasihMismatches();
    if (!forceRefresh && this.state.fasihCache?.key === key && this.state.fasihCache?.data) {
      this.state.fasihCache.data.mismatches = mismatches;
      return this.state.fasihCache.data;
    }

    const fasihRunner = new QueueRunner({
      concurrency: this.state.settings.fasihConcurrency,
      delayMs: this.state.settings.fasihDelayMs,
      maxRetries: this.state.settings.maxRetries,
      onLog: (lvl, msg) => this.addLog(lvl, msg)
    });
    if (updateActiveRunner) {
      this.state.runner = fasihRunner;
    }

    const data = await crawlFasihTargets({
      api: this.fasihApi,
      runner: fasihRunner,
      targets,
      filterValues: this.state.filterValues,
      filterTargetType: this.state.settings.fasihFilterTargetType,
      resolveOfficers: this.state.settings.fasihResolveOfficers,
      allocation: this.state.allocation,
      onProgress
    });
    data.mismatches = mismatches;
    this.state.fasihCache = { key, data };
    return data;
  }

  detectLayoutFromDom(layouts) {
    const activeLinks = document.querySelectorAll('[aria-current="page"], .router-link-active, nav button, aside a, aside button');
    for (const el of activeLinks) {
      const txt = (el.textContent || "").trim();
      if (!txt) continue;
      const found = layouts.find((l) => l.name === txt);
      if (found) return found.slug;
    }
    return null;
  }

  async loadInitialMetadata(force = false) {
    this.state.loadingMeta = true;
    this.state.metaError = null;
    this.renderActiveTab();

    try {
      if (force) this.discoverer.clearCache();
      const layouts = await this.discoverer.getLayouts(force);
      this.state.layouts = layouts;

      const initialSlug =
        this.state.observedSlug ||
        this.detectLayoutFromDom(layouts) ||
        layouts.find((l) => l.slug === "spkrt27-pemutakhiran")?.slug ||
        layouts.find((l) => l.isDefault)?.slug ||
        layouts[0]?.slug;

      if (initialSlug) {
        await this.selectLayout(initialSlug, force);
      }
    } catch (err) {
      this.state.metaError = err.message;
    } finally {
      this.state.loadingMeta = false;
      this.renderActiveTab();
    }
  }

  async selectLayout(slug, force = false) {
    this.state.loadingMeta = true;
    this.state.metaError = null;
    this.state.selectedSlug = slug;
    this.renderActiveTab();

    try {
      const bundle = await this.discoverer.getLayoutBundle(slug, force);
      this.state.bundle = bundle;

      const resolvedFilters = resolveInitialFilterValues(bundle.filterDefs, this.state.observedFilters);
      this.state.filterValues = resolvedFilters;
      this.state.optionsByField = await this.discoverer.resolveAllFilterOptions(bundle.filterDefs, resolvedFilters);
      this.state.selectedTableIds = new Set(bundle.tables.length > 0 ? [bundle.tables[0].id] : []);

      const firstDrill = bundle.tables.find((t) => t.kind === "drilldown");
      const firstPag = bundle.tables.find((t) => t.kind === "paginated");
      if (this.state.explorerMode === "wilayah" && firstDrill) {
        this.state.explorerTableId = firstDrill.id;
      } else if (this.state.explorerMode === "paginated" && firstPag) {
        this.state.explorerTableId = firstPag.id;
      } else {
        this.state.explorerTableId = bundle.tables[0]?.id || null;
      }

      if (this.state.fasihSurveys.length > 0 && !this.state.fasihUserCustomized) {
        const auto = autoSelectSurveysAndPeriods({
          surveys: this.state.fasihSurveys,
          periodsBySurveyId: this.state.fasihPeriodsBySurvey,
          dipContext: this.getDipContext()
        });
        this.state.fasihSelectedTargets = auto.map((a) => ({ surveyId: a.surveyId, periodId: a.periodId }));
      }
    } catch (err) {
      this.state.metaError = err.message;
    } finally {
      this.state.loadingMeta = false;
      this.renderActiveTab();
    }
  }

  async onFilterChanged(field, value) {
    this.state.filterValues[field] = value;
    if (this.state.bundle) {
      this.state.optionsByField = await this.discoverer.resolveAllFilterOptions(
        this.state.bundle.filterDefs,
        this.state.filterValues
      );
      for (const f of this.state.bundle.filterDefs) {
        const opts = this.state.optionsByField[f.targetField];
        if (!opts || opts.length === 0) continue;
        const validSet = new Set(opts.map((o) => String(o.value)));
        const cur = this.state.filterValues[f.targetField];
        if (Array.isArray(cur)) {
          const filtered = cur.filter((v) => validSet.has(String(v)));
          this.state.filterValues[f.targetField] = filtered.length > 0 ? filtered : [String(opts[0].value)];
        } else if (cur !== undefined && cur !== "" && !validSet.has(String(cur))) {
          this.state.filterValues[f.targetField] = String(opts[0].value);
        }
      }
    }
    this.renderFiltersOnly();
    if (this.state.includeFasih && !this.state.fasihUserCustomized && this.state.fasihSurveys.length > 0) {
      const auto = autoSelectSurveysAndPeriods({
        surveys: this.state.fasihSurveys,
        periodsBySurveyId: this.state.fasihPeriodsBySurvey,
        dipContext: this.getDipContext()
      });
      this.state.fasihSelectedTargets = auto.map((a) => ({ surveyId: a.surveyId, periodId: a.periodId }));
    }
    if (this.state.isOpen && this.state.activeTab === "export" && this.state.includeFasih) {
      this.renderActiveTab();
    }
  }

  syncFiltersFromPage() {
    if (!this.state.bundle) return;
    const synced = resolveInitialFilterValues(this.state.bundle.filterDefs, this.state.observedFilters);
    this.state.filterValues = synced;
    this.discoverer.resolveAllFilterOptions(this.state.bundle.filterDefs, synced).then((opts) => {
      this.state.optionsByField = opts;
      this.renderActiveTab();
    });
  }

  addLog(level, msg) {
    const ts = new Date().toLocaleTimeString("id-ID", { hour12: false });
    this.state.logs.push({ level, msg: `[${ts}] ${msg}` });
    if (this.state.logs.length > 60) this.state.logs.shift();
    this.updateProgressUi();
  }

  updateProgressUi() {
    if (this.els.launcherDot) {
      this.els.launcherDot.classList.toggle("busy", this.state.isRunning);
    }
    const area = this.shadow?.getElementById("progressArea");
    if (!area) return;

    const { isRunning, isPaused, progress, logs } = this.state;
    if (!isRunning && logs.length === 0) {
      area.innerHTML = "";
      return;
    }

    const pct =
      progress.requestsQueued > 0 ? Math.min(100, Math.round((progress.requestsDone / progress.requestsQueued) * 100)) : 0;

    area.innerHTML = `
      <div class="progress-wrap">
        <div class="row-between">
          <strong>${isRunning ? (isPaused ? "Dijeda" : "Mengambil Data...") : "Log Proses"}</strong>
          <span class="muted">${progress.requestsDone}/${progress.requestsQueued} req · ${progress.rowsCollected} baris</span>
        </div>
        <div class="progress-bar-bg">
          <div class="progress-bar-fill ${isRunning && progress.requestsQueued === 0 ? "indeterminate" : ""}" style="width:${pct}%"></div>
        </div>
        ${progress.label ? `<div class="muted">${escapeHtml(progress.label)}</div>` : ""}
        ${
          isRunning
            ? `<div class="row-gap">
                <button type="button" class="btn btn-secondary btn-sm" id="btnPauseResume">
                  ${isPaused ? `${ICONS.play(12)}<span>Lanjut</span>` : `${ICONS.pause(12)}<span>Jeda</span>`}
                </button>
                <button type="button" class="btn btn-danger btn-sm" id="btnCancel">
                  ${ICONS.close(12)}<span>Batal</span>
                </button>
               </div>`
            : ""
        }
        ${
          logs.length > 0
            ? `<div class="log-box">${logs
                .slice(-10)
                .map((l) => `<div class="log-line ${escapeHtml(l.level)}">${escapeHtml(l.msg)}</div>`)
                .join("")}</div>`
            : ""
        }
      </div>
    `;

    this.shadow.getElementById("btnPauseResume")?.addEventListener("click", () => {
      if (!this.state.runner) return;
      if (this.state.isPaused) {
        this.state.isPaused = false;
        this.state.runner.resume();
      } else {
        this.state.isPaused = true;
        this.state.runner.pause();
      }
      this.updateProgressUi();
    });

    this.shadow.getElementById("btnCancel")?.addEventListener("click", () => {
      this.state.runner?.cancel();
    });
  }

  renderActiveTab() {
    const body = this.els.drawerBody;
    if (!body) return;

    if (this.state.loadingMeta) {
      body.innerHTML = `<div class="alert alert-info">Memuat data dashboard...</div>`;
      return;
    }

    if (this.state.metaError) {
      body.innerHTML = `
        <div class="alert alert-err">${escapeHtml(this.state.metaError)}</div>
        <button type="button" class="btn btn-primary" id="btnRetryMeta">${ICONS.refresh(13)}<span>Muat Ulang</span></button>
      `;
      this.shadow.getElementById("btnRetryMeta")?.addEventListener("click", () => this.loadInitialMetadata(true));
      return;
    }

    switch (this.state.activeTab) {
      case "export":
        this.renderExportTab(body);
        break;
      case "monitor":
        this.renderMonitorTab(body);
        break;
      case "presets":
        this.renderPresetsTab(body);
        break;
      case "settings":
        this.renderSettingsTab(body);
        break;
    }
  }

  renderFilterInputsHtml() {
    const bundle = this.state.bundle;
    if (!bundle || !bundle.filterDefs.length) {
      return `<div class="muted">Tidak ada filter pada tab ini.</div>`;
    }

    const parts = [];
    for (const f of bundle.filterDefs) {
      if (f.isActive === false) continue;
      const opts = this.state.optionsByField[f.targetField] || [];
      const cur = this.state.filterValues[f.targetField];

      if (f.type === "multi_select") {
        const selectedArr = Array.isArray(cur) ? cur.map(String) : [];
        const formatOptLabel = (o) => {
          const valStr = String(o.value ?? "");
          const lblStr = String(o.label ?? "");
          if (!valStr || lblStr.toLowerCase().startsWith(valStr.toLowerCase())) return lblStr;
          return `${valStr} · ${lblStr}`;
        };
        const isCompactQuarter = opts.length > 0 && opts.length <= 4 && /triwulan/i.test(f.targetField || f.name);

        if (isCompactQuarter) {
          parts.push(`
            <div>
              <label class="field-label">${escapeHtml(f.name)} (${selectedArr.length}/${opts.length})</label>
              <div class="triwulan-grid">
                ${opts
                  .map((o) => {
                    const isChecked = selectedArr.includes(String(o.value));
                    return `
                      <label class="triwulan-item ${isChecked ? "checked" : ""}">
                        <input type="checkbox" data-filter-multi="${escapeHtml(f.targetField)}" value="${escapeHtml(o.value)}" ${
                      isChecked ? "checked" : ""
                    } />
                        <span>${escapeHtml(formatOptLabel(o))}</span>
                      </label>
                    `;
                  })
                  .join("")}
              </div>
            </div>
          `);
        } else {
          parts.push(`
            <div>
              <div class="row-between" style="margin-bottom:3px;">
                <label class="field-label" style="margin:0;">${escapeHtml(f.name)} (${selectedArr.length}/${opts.length})</label>
                <div class="row-gap">
                  <button type="button" class="btn btn-secondary btn-sm" data-multi-all="${escapeHtml(f.targetField)}">Semua</button>
                  <button type="button" class="btn btn-secondary btn-sm" data-multi-none="${escapeHtml(f.targetField)}">Kosong</button>
                </div>
              </div>
              <div class="multi-box">
                ${
                  opts.length === 0
                    ? `<div class="muted" style="padding:4px;">Kosong</div>`
                    : opts
                        .map(
                          (o) => `
                    <label class="multi-opt">
                      <input type="checkbox" data-filter-multi="${escapeHtml(f.targetField)}" value="${escapeHtml(o.value)}" ${
                            selectedArr.includes(String(o.value)) ? "checked" : ""
                          } />
                      <span>${escapeHtml(formatOptLabel(o))}</span>
                    </label>`
                        )
                        .join("")
                }
              </div>
            </div>
          `);
        }
      } else {
        parts.push(`
          <div>
            <label class="field-label">${escapeHtml(f.name)}</label>
            <select data-filter-single="${escapeHtml(f.targetField)}">
              ${
                opts.length === 0
                  ? `<option value="${escapeHtml(cur ?? "")}">${escapeHtml(cur ?? "-")}</option>`
                  : opts
                      .map(
                        (o) =>
                          `<option value="${escapeHtml(o.value)}" ${String(cur) === String(o.value) ? "selected" : ""}>${escapeHtml(
                            o.label
                          )}</option>`
                      )
                      .join("")
              }
            </select>
          </div>
        `);
      }
    }
    return parts.join("");
  }

  bindFilterEvents(container) {
    container.querySelectorAll("[data-filter-single]").forEach((sel) => {
      sel.addEventListener("change", () => this.onFilterChanged(sel.dataset.filterSingle, sel.value));
    });

    container.querySelectorAll("[data-filter-multi]").forEach((cb) => {
      cb.addEventListener("change", () => {
        const field = cb.dataset.filterMulti;
        const checked = [...container.querySelectorAll(`[data-filter-multi="${CSS.escape(field)}"]:checked`)].map(
          (el) => el.value
        );
        this.onFilterChanged(field, checked);
      });
    });

    container.querySelectorAll("[data-multi-all]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const field = btn.dataset.multiAll;
        const allVals = (this.state.optionsByField[field] || []).map((o) => String(o.value));
        this.onFilterChanged(field, allVals);
      });
    });

    container.querySelectorAll("[data-multi-none]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const field = btn.dataset.multiNone;
        this.onFilterChanged(field, []);
      });
    });
  }

  renderFiltersOnly() {
    const el = this.shadow.getElementById("filterContainer");
    if (!el) return;
    el.innerHTML = this.renderFilterInputsHtml();
    this.bindFilterEvents(el);
  }

  renderFasihCardHtml() {
    const fs = this.state.fasihSession;
    const isActive = Boolean(fs?.active);
    const includeFasih = this.state.includeFasih;
    const selectedMap = new Map((this.state.fasihSelectedTargets || []).map((t) => [t.surveyId, t.periodId]));
    const dipCtx = this.getDipContext();
    const mismatches = includeFasih && isActive ? this.getFasihMismatches() : [];
    const cachedCount = this.state.fasihCache?.data?.records?.length || 0;

    let bodyHtml = "";
    if (!isActive) {
      bodyHtml = `
        <div class="alert alert-warn">
          Sesi <strong>fasih-sm.bps.go.id</strong> belum aktif. Login terlebih dahulu di browser yang sama agar ekstensi bisa mengambil status Open, Draft, Submit, dan Reject.
        </div>
        <div class="row-gap">
          <button type="button" class="btn btn-primary btn-sm" id="btnFasihLogin">Login FASIH-SM</button>
          <button type="button" class="btn btn-secondary btn-sm" id="btnFasihCheck">${ICONS.refresh(12)}<span>Cek Sesi</span></button>
        </div>
      `;
    } else if (includeFasih) {
      if (this.state.fasihLoadingMeta) {
        bodyHtml = `<div class="muted">Memuat daftar survei FASIH-SM...</div>`;
      } else if (this.state.fasihMetaError) {
        bodyHtml = `
          <div class="alert alert-err">${escapeHtml(this.state.fasihMetaError)}</div>
          <button type="button" class="btn btn-secondary btn-sm" id="btnFasihReloadSurveys">${ICONS.refresh(12)}<span>Muat Ulang Survei</span></button>
        `;
      } else if (this.state.fasihSurveys.length === 0) {
        bodyHtml = `
          <div class="muted">Daftar survei FASIH-SM belum dimuat.</div>
          <button type="button" class="btn btn-secondary btn-sm" id="btnFasihReloadSurveys">${ICONS.refresh(12)}<span>Muat Survei FASIH</span></button>
        `;
      } else {
        const itemsHtml = this.state.fasihSurveys
          .map((s) => {
            const checked = selectedMap.has(s.id);
            const hay = `${s.name || ""} ${s.description || ""}`;
            const famMatch = dipCtx.familyPatterns?.some((re) => re.test(hay));
            const isTrain =
              String(s.surveyType || "").toLowerCase() === "pelatihan" ||
              String(s.surveyType || "").toLowerCase() === "ujicoba" ||
              /\[(pelatihan|ujicoba)\]/i.test(hay);
            const periods = this.state.fasihPeriodsBySurvey[s.id] || [];
            const chosenPeriod = selectedMap.get(s.id) || "";

            return `
              <div class="fasih-survey-item ${checked ? "selected" : ""}">
                <label class="fasih-survey-head">
                  <input type="checkbox" data-fasih-survey="${escapeHtml(s.id)}" ${checked ? "checked" : ""} />
                  <div class="table-item-info">
                    <div class="table-item-title">${escapeHtml(s.name)}</div>
                    <div class="table-item-meta">
                      ${famMatch ? `<span class="tag tag-green">Cocok ${escapeHtml(dipCtx.label)}</span>` : `<span class="tag tag-slate">Kosakata Lain</span>`}
                      ${isTrain ? `<span class="tag tag-amber">${escapeHtml(s.surveyType || "Latihan")}</span>` : ""}
                    </div>
                  </div>
                </label>
                ${
                  checked
                    ? `<select data-fasih-period="${escapeHtml(s.id)}">
                        ${
                          periods.length === 0
                            ? `<option value="">Memuat periode...</option>`
                            : periods
                                .map(
                                  (p) =>
                                    `<option value="${escapeHtml(p.id)}" ${p.id === chosenPeriod ? "selected" : ""}>${escapeHtml(
                                      p.name
                                    )}${p.isActive || p.status === "ACTIVE" ? " (Aktif)" : ""}</option>`
                                )
                                .join("")
                        }
                      </select>`
                    : ""
                }
              </div>
            `;
          })
          .join("");

        bodyHtml = `
          <div class="row-between">
            <span class="muted">${selectedMap.size} survei dipilih (bisa lebih dari 1)</span>
            <button type="button" class="btn btn-secondary btn-sm" id="btnFasihReloadSurveys">${ICONS.refresh(12)}<span>Refresh</span></button>
          </div>
          <div class="fasih-survey-list">${itemsHtml}</div>
          ${
            mismatches.length > 0
              ? `<div class="alert alert-warn">${mismatches.map((m) => `<div>• ${escapeHtml(m.message)}</div>`).join("")}</div>`
              : ""
          }
          <div class="row-between">
            <span class="muted">${cachedCount > 0 ? `Cache siap: ${cachedCount} baris` : "Belum ditarik di sesi ini"}</span>
            <div class="row-gap">
              ${
                cachedCount > 0
                  ? `<button type="button" class="btn btn-secondary btn-sm" id="btnFasihRefreshCache" ${this.state.isRunning ? "disabled" : ""}>Tarik Ulang</button>`
                  : ""
              }
              <button type="button" class="btn btn-secondary btn-sm" id="btnExportFasihOnly" ${
                this.state.isRunning || selectedMap.size === 0 ? "disabled" : ""
              }>Tarik FASIH Saja</button>
            </div>
          </div>
        `;
      }
    }

    return `
      <div class="card" id="tourFasihCard">
        <div class="card-header">
          <span class="card-title">Koneksi FASIH-SM</span>
          <span class="tag ${isActive ? "tag-green" : "tag-red"}">${isActive ? "Terhubung" : "Belum Login"}</span>
        </div>
        <label class="check-row ${includeFasih ? "checked" : ""}" style="border:1px solid #e2e8f0;border-radius:8px;">
          <span class="check-row-left">
            <input type="checkbox" id="cbIncludeFasih" ${includeFasih ? "checked" : ""} />
            <span>Sertakan Status Open / Draft / Submit / Reject</span>
          </span>
        </label>
        ${bodyHtml}
      </div>
    `;
  }

  bindFasihCardEvents() {
    this.shadow.getElementById("cbIncludeFasih")?.addEventListener("change", async (e) => {
      this.state.includeFasih = e.target.checked;
      if (this.state.includeFasih && this.state.fasihSurveys.length === 0) {
        await this.loadFasihSurveysAndAutoMatch(false);
      } else {
        this.renderActiveTab();
      }
    });

    this.shadow.getElementById("btnFasihLogin")?.addEventListener("click", () => this.fasihApi.openLoginTab());
    this.shadow.getElementById("btnFasihCheck")?.addEventListener("click", () => this.refreshFasihSession());
    this.shadow.getElementById("btnFasihReloadSurveys")?.addEventListener("click", () => this.loadFasihSurveysAndAutoMatch(true));

    this.shadow.querySelectorAll("[data-fasih-survey]").forEach((cb) => {
      cb.addEventListener("change", async () => {
        const sid = cb.dataset.fasihSurvey;
        this.state.fasihUserCustomized = true;
        if (cb.checked) {
          const periods = await this.ensureFasihPeriodsLoaded(sid, false);
          const defaultPid = periods.find((p) => p.isActive || p.status === "ACTIVE")?.id || periods[0]?.id || "";
          if (!this.state.fasihSelectedTargets.some((t) => t.surveyId === sid)) {
            this.state.fasihSelectedTargets = [...this.state.fasihSelectedTargets, { surveyId: sid, periodId: defaultPid }];
          }
        } else {
          this.state.fasihSelectedTargets = this.state.fasihSelectedTargets.filter((t) => t.surveyId !== sid);
        }
        this.renderActiveTab();
      });
    });

    this.shadow.querySelectorAll("[data-fasih-period]").forEach((sel) => {
      sel.addEventListener("change", () => {
        const sid = sel.dataset.fasihPeriod;
        this.state.fasihUserCustomized = true;
        this.state.fasihSelectedTargets = this.state.fasihSelectedTargets.map((t) =>
          t.surveyId === sid ? { ...t, periodId: sel.value } : t
        );
        this.renderActiveTab();
      });
    });

    this.shadow.getElementById("btnFasihRefreshCache")?.addEventListener("click", () => {
      this.runExportFlow({ fasihOnly: true, forceRefreshFasih: true });
    });

    this.shadow.getElementById("btnExportFasihOnly")?.addEventListener("click", () => {
      this.runExportFlow({ fasihOnly: true });
    });
  }

  renderExportTab(body) {
    const bundle = this.state.bundle;
    const tables = bundle?.tables || [];
    const selectedTables = tables.filter((t) => this.state.selectedTableIds.has(t.id));
    const hasDrilldownSelected = selectedTables.some((t) => t.kind === "drilldown");
    const hasRowDetailCapable = selectedTables.some((t) => Boolean(t.rowDetailTable));
    const alloc = this.state.allocation;

    const allSupportedSet = new Set();
    selectedTables.forEach((t) => getSupportedLevels(t).forEach((l) => allSupportedSet.add(l)));

    body.innerHTML = `
      <div class="card" id="tourSourceCard">
        <div class="card-header">
          <span class="card-title">Tab &amp; Tabel</span>
          <button type="button" class="btn btn-secondary btn-sm" id="btnRefreshMeta">${ICONS.refresh(12)}<span>Refresh</span></button>
        </div>
        <select id="layoutSelect">
          ${this.state.layouts
            .map(
              (l) =>
                `<option value="${escapeHtml(l.slug)}" ${l.slug === this.state.selectedSlug ? "selected" : ""}>${escapeHtml(
                  l.name
                )}${l.slug === this.state.observedSlug ? " (Aktif)" : ""}</option>`
            )
            .join("")}
        </select>

        <div class="row-between">
          <span class="muted">${selectedTables.length} dari ${tables.length} tabel dipilih</span>
          <div class="row-gap">
            <button type="button" class="btn btn-secondary btn-sm" id="btnSelectAllTables">Semua</button>
            <button type="button" class="btn btn-secondary btn-sm" id="btnClearTables">Reset</button>
          </div>
        </div>

        <div class="table-list">
          ${
            tables.length === 0
              ? `<div class="muted">Tab ini tidak memiliki tabel detail.</div>`
              : tables
                  .map((t) => {
                    const checked = this.state.selectedTableIds.has(t.id);
                    const sup = getSupportedLevels(t);
                    const maxLbl = sup.length > 0 ? LEVEL_LABELS[sup[sup.length - 1]] : "-";
                    return `
                      <label class="table-item ${checked ? "selected" : ""}">
                        <input type="checkbox" data-table-id="${escapeHtml(t.id)}" ${checked ? "checked" : ""} />
                        <div class="table-item-info">
                          <div class="table-item-title">${escapeHtml(formatReadableTableTitle(t))}</div>
                          <div class="table-item-meta">
                            ${
                              t.kind === "drilldown"
                                ? `<span class="tag tag-green">s.d. ${escapeHtml(maxLbl)}</span>`
                                : `<span class="tag tag-blue">Daftar Baris</span>`
                            }
                            ${t.rowDetailTable ? `<span class="tag">+ Daftar Rumah Tangga</span>` : ""}
                          </div>
                        </div>
                      </label>
                    `;
                  })
                  .join("")
          }
        </div>
      </div>

      <div class="card" id="tourFilterCard">
        <div class="card-header">
          <span class="card-title">Filter</span>
          <button type="button" class="btn btn-secondary btn-sm" id="btnSyncPageFilters">${ICONS.refresh(12)}<span>Sinkron</span></button>
        </div>
        <div id="filterContainer" style="display:flex;flex-direction:column;gap:8px;">${this.renderFilterInputsHtml()}</div>
      </div>

      ${this.renderFasihCardHtml()}

      <div class="card" id="tourAllocCard">
        <div class="card-header">
          <span class="card-title">Alokasi Petugas</span>
          <div class="row-gap">
            <button type="button" class="btn btn-secondary btn-sm" id="btnDownloadAllocTpl">${ICONS.download(12)}<span>Template</span></button>
            <button type="button" class="btn btn-secondary btn-sm" id="btnUploadAlloc">${ICONS.upload(12)}<span>Upload</span></button>
            ${
              alloc
                ? `<button type="button" class="btn btn-danger btn-sm" id="btnClearAlloc" title="Hapus alokasi">${ICONS.trash(12)}</button>`
                : ""
            }
          </div>
        </div>
        <input type="file" id="allocFileInput" accept=".xlsx" style="display:none;" />
        <div class="alloc-bar ${alloc ? "active" : ""}">
          <div class="row-gap" style="flex:1;min-width:0;">
            ${ICONS.users(14)}
            <span style="font-size:12px;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">
              ${
                alloc
                  ? `${escapeHtml(alloc.fileName)} · ${alloc.totalSls} SLS (${alloc.totalPml} PML, ${alloc.totalPcl} PCL)`
                  : "Belum ada file alokasi"
              }
            </span>
          </div>
          ${alloc ? `<span class="tag tag-green">Aktif</span>` : `<span class="tag">Opsional</span>`}
        </div>
        ${
          this.state.allocStatusMsg
            ? `<div class="alert ${this.state.allocStatusMsg.err ? "alert-err" : "alert-ok"}">${escapeHtml(
                this.state.allocStatusMsg.text
              )}</div>`
            : ""
        }
      </div>

      <div class="card" id="tourOutputCard">
        <div class="card-header">
          <span class="card-title">Level &amp; Output</span>
        </div>
        ${
          hasDrilldownSelected
            ? `
            <div class="sub-label">Level Wilayah</div>
            <div class="check-list">
              ${LEVEL_ORDER.map((lvl) => {
                const supported = allSupportedSet.has(lvl);
                const checked = this.state.selectedLevels.includes(lvl) && supported;
                return `
                  <label class="check-row ${checked ? "checked" : ""} ${!supported ? "disabled" : ""}">
                    <span class="check-row-left">
                      <input type="checkbox" data-level="${lvl}" ${checked ? "checked" : ""} ${!supported ? "disabled" : ""} />
                      <span>${escapeHtml(LEVEL_LABELS[lvl])}</span>
                    </span>
                    ${!supported ? `<span class="check-row-sub">Tidak tersedia</span>` : ""}
                  </label>
                `;
              }).join("")}
            </div>`
            : ""
        }

        <div class="sub-label">Opsi Tambahan</div>
        <div class="check-list">
          ${
            hasRowDetailCapable
              ? `
              <label class="check-row ${this.state.includeRowDetail ? "checked" : ""}">
                <span class="check-row-left">
                  <input type="checkbox" id="cbIncludeRowDetail" ${this.state.includeRowDetail ? "checked" : ""} />
                  <span>Sertakan Daftar Rumah Tangga</span>
                </span>
              </label>`
              : ""
          }
          <label class="check-row ${this.state.settings.skipEmpty ? "checked" : ""}">
            <span class="check-row-left">
              <input type="checkbox" id="cbSkipEmpty" ${this.state.settings.skipEmpty ? "checked" : ""} />
              <span>Lewati wilayah kosong</span>
            </span>
          </label>
        </div>

        <div class="sub-label">Format File</div>
        <select id="outputModeSelect">
          <option value="single_xlsx" ${this.state.outputMode === "single_xlsx" ? "selected" : ""}>1 File Excel (.xlsx)</option>
          <option value="zip_by_table" ${this.state.outputMode === "zip_by_table" ? "selected" : ""}>ZIP — Pisah per Tabel (.zip)</option>
          <option value="zip_by_level" ${this.state.outputMode === "zip_by_level" ? "selected" : ""}>ZIP — Pisah per Level (.zip)</option>
          <option value="zip_by_kab" ${this.state.outputMode === "zip_by_kab" ? "selected" : ""}>ZIP — Pisah per Kab/Kota (.zip)</option>
          <option value="zip_by_kec" ${this.state.outputMode === "zip_by_kec" ? "selected" : ""}>ZIP — Pisah per Kecamatan (.zip)</option>
        </select>

        <button type="button" class="btn btn-primary btn-block" id="btnStartExport" ${
          this.state.isRunning || (selectedTables.length === 0 && !(this.state.includeFasih && this.state.fasihSelectedTargets.length > 0))
            ? "disabled"
            : ""
        }>
          ${ICONS.download(14)}
          <span>${
            this.state.isRunning
              ? "Memproses..."
              : selectedTables.length === 0 && this.state.includeFasih
              ? "Download Excel (FASIH Saja)"
              : `Download Excel (${selectedTables.length} Tabel${this.state.includeFasih ? " + FASIH" : ""})`
          }</span>
        </button>
      </div>

      <div id="progressArea"></div>
    `;

    this.shadow.getElementById("btnRefreshMeta")?.addEventListener("click", () => this.loadInitialMetadata(true));
    this.shadow.getElementById("layoutSelect")?.addEventListener("change", (e) => this.selectLayout(e.target.value, false));
    this.shadow.getElementById("btnSyncPageFilters")?.addEventListener("click", () => this.syncFiltersFromPage());

    this.shadow.getElementById("btnSelectAllTables")?.addEventListener("click", () => {
      this.state.selectedTableIds = new Set(tables.map((t) => t.id));
      this.renderActiveTab();
    });
    this.shadow.getElementById("btnClearTables")?.addEventListener("click", () => {
      this.state.selectedTableIds = new Set();
      this.renderActiveTab();
    });

    this.shadow.querySelectorAll("[data-table-id]").forEach((cb) => {
      cb.addEventListener("change", () => {
        if (cb.checked) this.state.selectedTableIds.add(cb.dataset.tableId);
        else this.state.selectedTableIds.delete(cb.dataset.tableId);
        this.renderActiveTab();
      });
    });

    const fc = this.shadow.getElementById("filterContainer");
    if (fc) this.bindFilterEvents(fc);
    this.bindFasihCardEvents();

    this.shadow.getElementById("btnDownloadAllocTpl")?.addEventListener("click", async () => {
      const bytes = await buildAllocationTemplateBytes();
      triggerFileDownload(
        bytes,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Template_Alokasi_Petugas_SPKRT2027.xlsx"
      );
    });

    const fileInput = this.shadow.getElementById("allocFileInput");
    this.shadow.getElementById("btnUploadAlloc")?.addEventListener("click", () => fileInput?.click());
    fileInput?.addEventListener("change", async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        const buf = await file.arrayBuffer();
        const parsed = await parseAllocationWorkbook(buf, file.name);
        this.state.allocation = parsed;
        this.state.allocStatusMsg = {
          err: false,
          text: `Alokasi dimuat: ${parsed.totalSls} SLS, ${parsed.totalPml} PML, ${parsed.totalPcl} PCL.`
        };
        await saveStorageState({ allocation: parsed });
      } catch (err) {
        this.state.allocStatusMsg = { err: true, text: err.message };
      }
      this.renderActiveTab();
    });

    this.shadow.getElementById("btnClearAlloc")?.addEventListener("click", async () => {
      this.state.allocation = null;
      this.state.allocStatusMsg = null;
      this.state.explorerPmlFilter = "";
      this.state.explorerPclFilter = "";
      await saveStorageState({ allocation: null });
      this.renderActiveTab();
    });

    this.shadow.querySelectorAll("[data-level]").forEach((cb) => {
      cb.addEventListener("change", () => {
        this.state.selectedLevels = [...this.shadow.querySelectorAll("[data-level]:checked")].map((el) => el.dataset.level);
        this.renderActiveTab();
      });
    });

    this.shadow.getElementById("cbIncludeRowDetail")?.addEventListener("change", (e) => {
      this.state.includeRowDetail = e.target.checked;
      this.renderActiveTab();
    });

    this.shadow.getElementById("cbSkipEmpty")?.addEventListener("change", async (e) => {
      this.state.settings.skipEmpty = e.target.checked;
      await saveStorageState({ settings: this.state.settings });
      this.renderActiveTab();
    });

    this.shadow.getElementById("outputModeSelect")?.addEventListener("change", (e) => {
      this.state.outputMode = e.target.value;
    });

    this.shadow.getElementById("btnStartExport")?.addEventListener("click", () => this.runExportFlow());
    this.updateProgressUi();
  }

  buildFilterSummaryList() {
    const bundle = this.state.bundle;
    if (!bundle) return [];
    const summary = [];
    for (const f of bundle.filterDefs) {
      if (f.isActive === false) continue;
      const val = this.state.filterValues[f.targetField];
      const opts = this.state.optionsByField[f.targetField] || [];
      const optMap = new Map(opts.map((o) => [String(o.value), o.label]));
      if (Array.isArray(val)) {
        const readable = val.map((v) => `${v}${optMap.has(String(v)) ? ` (${optMap.get(String(v))})` : ""}`).join(", ");
        summary.push([f.name, readable || "Semua"]);
      } else {
        const vStr = val === undefined || val === "" ? "Semua" : `${val}${optMap.has(String(val)) ? ` (${optMap.get(String(val))})` : ""}`;
        summary.push([f.name, vStr]);
      }
    }
    return summary;
  }

  ensureRequiredFiltersForPaginated(table) {
    if (!table.requiredFilterIds?.length || !this.state.bundle) return;
    const byId = new Map(this.state.bundle.filterDefs.map((f) => [f.id, f]));
    for (const reqId of table.requiredFilterIds) {
      const f = byId.get(reqId);
      if (!f) continue;
      const val = this.state.filterValues[f.targetField];
      const empty = val === undefined || val === null || val === "" || (Array.isArray(val) && val.length === 0);
      if (empty) {
        const opts = this.state.optionsByField[f.targetField] || [];
        if (opts.length > 0) {
          this.state.filterValues[f.targetField] = f.type === "multi_select" ? opts.map((o) => String(o.value)) : String(opts[0].value);
        } else {
          throw new Error(`Tabel "${table.title}" memerlukan filter "${f.name}".`);
        }
      }
    }
  }

  async runExportFlow(overrideConfig = null) {
    if (this.state.isRunning) return;
    const bundle = this.state.bundle;
    if (!bundle && !overrideConfig?.fasihOnly) return;

    const fasihOnly = Boolean(overrideConfig?.fasihOnly);
    const useFasih = Boolean(fasihOnly || (overrideConfig?.includeFasih ?? this.state.includeFasih));
    const tablesToRun = fasihOnly
      ? []
      : overrideConfig?.tables || bundle.tables.filter((t) => this.state.selectedTableIds.has(t.id));
    if (tablesToRun.length === 0 && !useFasih) return;

    const chosenLevels = overrideConfig?.levels || this.state.selectedLevels;
    const includeRowDetail = overrideConfig?.includeRowDetail ?? this.state.includeRowDetail;
    const outputMode = overrideConfig?.outputMode || this.state.outputMode;

    const runner = new QueueRunner({
      concurrency: this.state.settings.concurrency,
      delayMs: this.state.settings.delayMs,
      maxRetries: this.state.settings.maxRetries,
      onLog: (lvl, msg) => this.addLog(lvl, msg)
    });

    this.state.isRunning = true;
    this.state.isPaused = false;
    this.state.runner = runner;
    this.state.logs = [];
    this.state.progress = { requestsDone: 0, requestsQueued: 1, rowsCollected: 0, label: "" };
    this.renderActiveTab();

    const results = [];
    const crawledPaginatedDs = new Set();
    let totalExportedRows = 0;
    let fasihData = null;

    try {
      for (const table of tablesToRun) {
        if (table.kind === "drilldown") {
          const supported = getSupportedLevels(table);
          const effectiveLevels = supported.filter((l) => chosenLevels.includes(l));
          if (effectiveLevels.length === 0) {
            this.addLog("warn", `Melewati "${table.title}" (maks: ${LEVEL_LABELS[supported[supported.length - 1]]}).`);
            continue;
          }

          this.addLog("info", `Menarik ${formatReadableTableTitle(table)}...`);
          const res = await crawlDrilldownTable({
            api: this.api,
            runner,
            table,
            filterDefs: bundle.filterDefs,
            filterValues: this.state.filterValues,
            selectedLevels: effectiveLevels,
            skipEmpty: this.state.settings.skipEmpty,
            onProgress: (st) => {
              this.state.progress = { ...st, label: `${formatReadableTableTitle(table)} · ${st.currentLabel}` };
              this.updateProgressUi();
            }
          });
          totalExportedRows += res.stats.rowsCollected;
          results.push({ type: "drilldown", ...res });

          if (includeRowDetail && table.rowDetailTable && !crawledPaginatedDs.has(table.rowDetailTable.dataSourceId)) {
            crawledPaginatedDs.add(table.rowDetailTable.dataSourceId);
            const syntheticTable = {
              ...table.rowDetailTable,
              isRowDetail: true,
              parentTableKey: table.tableKey,
              tableKey: `${table.tableKey}_Daftar_Ruta`,
              parentTitle: formatReadableTableTitle(table),
              title: `${table.rowDetailTable.label} - ${formatReadableTableTitle(table)}`,
              layoutName: table.layoutName,
              layoutSlug: table.layoutSlug,
              filterFields: table.filterFields,
              requiredFilterIds: []
            };
            this.addLog("info", `Menarik Daftar Rumah Tangga (${formatReadableTableTitle(table)})...`);
            const pRes = await crawlPaginatedTable({
              api: this.api,
              runner,
              table: syntheticTable,
              filterDefs: bundle.filterDefs,
              filterValues: this.state.filterValues,
              pageSize: this.state.settings.pageSize,
              onProgress: (st) => {
                this.state.progress = { ...st, label: st.currentLabel };
                this.updateProgressUi();
              }
            });
            totalExportedRows += pRes.rows.length;
            results.push({ type: "paginated", ...pRes });
          }
        } else {
          if (crawledPaginatedDs.has(table.dataSourceId)) continue;
          crawledPaginatedDs.add(table.dataSourceId);
          this.ensureRequiredFiltersForPaginated(table);
          this.addLog("info", `Menarik ${formatReadableTableTitle(table)}...`);
          const pRes = await crawlPaginatedTable({
            api: this.api,
            runner,
            table,
            filterDefs: bundle.filterDefs,
            filterValues: this.state.filterValues,
            pageSize: this.state.settings.pageSize,
            onProgress: (st) => {
              this.state.progress = { ...st, label: st.currentLabel };
              this.updateProgressUi();
            }
          });
          totalExportedRows += pRes.rows.length;
          results.push({ type: "paginated", ...pRes });
        }
      }

      if (useFasih) {
        this.addLog("info", "Menarik status Open/Draft/Submit/Reject dari FASIH-SM...");
        fasihData = await this.ensureFasihData({
          forceRefresh: Boolean(overrideConfig?.forceRefreshFasih),
          updateActiveRunner: true,
          onProgress: (st) => {
            this.state.progress = { ...st, label: `FASIH-SM · ${st.currentLabel}` };
            this.updateProgressUi();
          }
        });
        totalExportedRows += fasihData.records.length;
        this.addLog("ok", `FASIH-SM: ${fasihData.records.length} dokumen siap digabung.`);
        for (const w of fasihData.mismatches || []) {
          this.addLog("warn", w.message);
        }
      }

      if (results.length === 0 && !fasihData) {
        throw new Error("Tidak ada data yang ditarik.");
      }

      this.state.progress.label = "Menyusun file...";
      this.updateProgressUi();

      const baseName =
        results.length === 0
          ? "SPKRT 2027 - Status FASIH-SM"
          : results.length === 1
          ? `SPKRT 2027 - ${sanitizeFilename(formatReadableTableTitle(results[0].table))}`
          : `SPKRT 2027 - ${sanitizeFilename(bundle.layout.name || "Semua Tabel")}`;

      const pkg = await packageExportResults(results, {
        outputMode,
        includePercentages: this.state.settings.includePercentages,
        includeTotals: this.state.settings.includeTotals,
        includeInfoSheet: this.state.settings.includeInfoSheet,
        filterSummary: this.buildFilterSummaryList(),
        allocation: this.state.allocation,
        fasihData,
        baseFilename: baseName
      });

      triggerFileDownload(pkg.bytes, pkg.mimeType, pkg.filename);
      this.addLog("ok", `Selesai: ${pkg.filename} (${totalExportedRows} baris).`);

      const historyEntry = {
        id: Date.now(),
        filename: pkg.filename,
        time: new Date().toLocaleString("id-ID"),
        tables: [...results.map((r) => formatReadableTableTitle(r.table)), ...(fasihData ? ["FASIH-SM"] : [])],
        rows: totalExportedRows
      };
      this.state.history = [historyEntry, ...this.state.history].slice(0, 15);
      await saveStorageState({ history: this.state.history });
    } catch (err) {
      this.addLog("error", err.message || "Gagal memproses export.");
    } finally {
      this.state.isRunning = false;
      this.state.isPaused = false;
      this.state.runner = null;
      this.renderActiveTab();
    }
  }

  renderMonitorTab(body) {
    const tables = this.state.bundle?.tables || [];
    const drillTables = tables.filter((t) => t.kind === "drilldown");
    const pagTables = tables.filter((t) => t.kind === "paginated");

    const activeTables = this.state.explorerMode === "wilayah" ? drillTables : pagTables;
    const selectedTable = activeTables.find((t) => t.id === this.state.explorerTableId) || activeTables[0] || null;
    if (selectedTable) this.state.explorerTableId = selectedTable.id;

    const supportedLvls = selectedTable ? getSupportedLevels(selectedTable) : [];
    if (supportedLvls.length > 0 && !supportedLvls.includes(this.state.explorerLevelFilter)) {
      this.state.explorerLevelFilter = supportedLvls[supportedLvls.length - 1];
    }

    const alloc = this.state.allocation;
    const fasihRecords = this.state.fasihCache?.data?.records || [];
    const pmlSet = new Set(alloc?.pmlList || []);
    const pclSet = new Set(alloc?.pclList || []);
    if (this.state.explorerMode === "fasih") {
      for (const r of fasihRecords) {
        if (r.pml && r.pml !== "-") pmlSet.add(r.pml);
        if (r.pcl && r.pcl !== "-") pclSet.add(r.pcl);
      }
    }
    const pmlOptions = [...pmlSet].sort((a, b) => a.localeCompare(b, "id"));
    const pclOptions = [...pclSet].sort((a, b) => a.localeCompare(b, "id"));
    const fasihSurveyOpts = this.state.fasihCache?.data?.targets || [];
    const fasihMismatches = this.state.explorerMode === "fasih" || this.state.includeFasih ? this.getFasihMismatches() : [];

    body.innerHTML = `
      <div class="card" id="tourMonitorCard">
        <div class="card-header">
          <span class="card-title">Pantau &amp; Cari</span>
          <div class="row-gap">
            <button type="button" class="btn btn-sm ${this.state.explorerMode === "wilayah" ? "btn-primary" : "btn-secondary"}" id="btnModeWilayah">Wilayah</button>
            <button type="button" class="btn btn-sm ${this.state.explorerMode === "paginated" ? "btn-primary" : "btn-secondary"}" id="btnModePag">Daftar Baris</button>
            <button type="button" class="btn btn-sm ${this.state.explorerMode === "fasih" ? "btn-primary" : "btn-secondary"}" id="btnModeFasih">FASIH-SM</button>
          </div>
        </div>

        ${
          this.state.explorerMode === "fasih"
            ? !this.state.fasihSession?.active
              ? `<div class="alert alert-warn">Sesi <strong>fasih-sm.bps.go.id</strong> belum login. Masuk terlebih dahulu untuk memantau status Open, Draft, Submit, dan Reject.</div>
                 <div class="row-gap">
                   <button type="button" class="btn btn-primary btn-sm" id="btnMonFasihLogin">Login FASIH-SM</button>
                   <button type="button" class="btn btn-secondary btn-sm" id="btnMonFasihCheck">${ICONS.refresh(12)}<span>Cek Sesi</span></button>
                 </div>`
              : `
                ${
                  fasihMismatches.length > 0
                    ? `<div class="alert alert-warn">${fasihMismatches.map((m) => `<div>• ${escapeHtml(m.message)}</div>`).join("")}</div>`
                    : ""
                }
                <div class="grid-2">
                  <div>
                    <label class="field-label">Status FASIH</label>
                    <select id="expFasihStatusSelect">
                      <option value="all" ${this.state.explorerFasihStatusFilter === "all" ? "selected" : ""}>Semua Status</option>
                      <option value="open" ${this.state.explorerFasihStatusFilter === "open" ? "selected" : ""}>Open</option>
                      <option value="draft" ${this.state.explorerFasihStatusFilter === "draft" ? "selected" : ""}>Draft</option>
                      <option value="submit" ${this.state.explorerFasihStatusFilter === "submit" ? "selected" : ""}>Submit</option>
                      <option value="reject" ${this.state.explorerFasihStatusFilter === "reject" ? "selected" : ""}>Reject</option>
                      <option value="completed" ${this.state.explorerFasihStatusFilter === "completed" ? "selected" : ""}>Selesai/Disetujui</option>
                    </select>
                  </div>
                  <div>
                    <label class="field-label">Jenis Baris</label>
                    <select id="expFasihTargetSelect">
                      <option value="all" ${this.state.explorerFasihTargetFilter === "all" ? "selected" : ""}>Semua (Target + Tambahan)</option>
                      <option value="target" ${this.state.explorerFasihTargetFilter === "target" ? "selected" : ""}>Target Prelist</option>
                      <option value="tambahan" ${this.state.explorerFasihTargetFilter === "tambahan" ? "selected" : ""}>Rumah Tangga Baru / Tambahan</option>
                    </select>
                  </div>
                </div>
                ${
                  fasihSurveyOpts.length > 1
                    ? `<div>
                        <label class="field-label">Survei FASIH</label>
                        <select id="expFasihSurveySelect">
                          <option value="">Semua Survei (${fasihSurveyOpts.length})</option>
                          ${fasihSurveyOpts
                            .map(
                              (t) =>
                                `<option value="${escapeHtml(t.surveyId)}" ${this.state.explorerFasihSurveyFilter === t.surveyId ? "selected" : ""}>${escapeHtml(
                                  t.surveyName
                                )} (${escapeHtml(t.periodName)})</option>`
                            )
                            .join("")}
                        </select>
                      </div>`
                    : ""
                }
                ${
                  pmlOptions.length > 0 || pclOptions.length > 0
                    ? `<div class="grid-2">
                        <div>
                          <label class="field-label">Filter PML</label>
                          <select id="expPmlSelect">
                            <option value="">Semua PML (${pmlOptions.length})</option>
                            ${pmlOptions
                              .map((p) => `<option value="${escapeHtml(p)}" ${this.state.explorerPmlFilter === p ? "selected" : ""}>${escapeHtml(p)}</option>`)
                              .join("")}
                          </select>
                        </div>
                        <div>
                          <label class="field-label">Filter PCL</label>
                          <select id="expPclSelect">
                            <option value="">Semua PCL (${pclOptions.length})</option>
                            ${pclOptions
                              .map((p) => `<option value="${escapeHtml(p)}" ${this.state.explorerPclFilter === p ? "selected" : ""}>${escapeHtml(p)}</option>`)
                              .join("")}
                          </select>
                        </div>
                      </div>`
                    : ""
                }
                <div class="row-gap">
                  <input type="text" id="expSearchInput" placeholder="Cari SLS, kode identitas, nama KRT/keluarga, petugas..." value="${escapeHtml(
                    this.state.explorerSearch
                  )}" style="flex:1;" />
                  <button type="button" class="btn btn-primary" id="btnLoadFasihExplorer" ${this.state.explorerLoading ? "disabled" : ""}>
                    ${ICONS.refresh(13)}
                    <span>${this.state.fasihCache ? "Refresh" : "Muat"}</span>
                  </button>
                </div>`
            : activeTables.length === 0
            ? `<div class="muted">Tidak ada tabel bertipe ini pada tab aktif.</div>`
            : `
          <select id="expTableSelect">
            ${activeTables
              .map((t) => `<option value="${escapeHtml(t.id)}" ${t.id === selectedTable?.id ? "selected" : ""}>${escapeHtml(formatReadableTableTitle(t))}</option>`)
              .join("")}
          </select>

          ${
            this.state.explorerMode === "wilayah"
              ? `
            <div class="grid-2">
              <div>
                <label class="field-label">Level</label>
                <select id="expLevelSelect">
                  ${supportedLvls
                    .map(
                      (l) =>
                        `<option value="${l}" ${l === this.state.explorerLevelFilter ? "selected" : ""}>${escapeHtml(
                          LEVEL_LABELS[l]
                        )}</option>`
                    )
                    .join("")}
                </select>
              </div>
              <div>
                <label class="field-label">Status</label>
                <select id="expStatusSelect">
                  <option value="all" ${this.state.explorerStatusFilter === "all" ? "selected" : ""}>Semua</option>
                  <option value="incomplete" ${this.state.explorerStatusFilter === "incomplete" ? "selected" : ""}>Belum 100%</option>
                  <option value="zero" ${this.state.explorerStatusFilter === "zero" ? "selected" : ""}>Masih 0%</option>
                  <option value="has_belum" ${this.state.explorerStatusFilter === "has_belum" ? "selected" : ""}>Ada Belum / Anomali</option>
                  <option value="fasih_has_reject" ${this.state.explorerStatusFilter === "fasih_has_reject" ? "selected" : ""}>Ada Reject FASIH</option>
                  <option value="fasih_has_pending" ${this.state.explorerStatusFilter === "fasih_has_pending" ? "selected" : ""}>Ada Open/Draft FASIH</option>
                </select>
              </div>
            </div>
            <label class="check-row ${this.state.includeFasih ? "checked" : ""}" style="border:1px solid #e2e8f0;border-radius:8px;">
              <span class="check-row-left">
                <input type="checkbox" id="cbMonitorFasih" ${this.state.includeFasih ? "checked" : ""} />
                <span>Gabungkan Kolom Status FASIH-SM</span>
              </span>
            </label>`
              : ""
          }

          ${
            alloc
              ? `
            <div class="grid-2">
              <div>
                <label class="field-label">Filter PML</label>
                <select id="expPmlSelect">
                  <option value="">Semua PML (${pmlOptions.length})</option>
                  ${pmlOptions
                    .map((p) => `<option value="${escapeHtml(p)}" ${this.state.explorerPmlFilter === p ? "selected" : ""}>${escapeHtml(p)}</option>`)
                    .join("")}
                </select>
              </div>
              <div>
                <label class="field-label">Filter PCL</label>
                <select id="expPclSelect">
                  <option value="">Semua PCL (${pclOptions.length})</option>
                  ${pclOptions
                    .map((p) => `<option value="${escapeHtml(p)}" ${this.state.explorerPclFilter === p ? "selected" : ""}>${escapeHtml(p)}</option>`)
                    .join("")}
                </select>
              </div>
            </div>`
              : ""
          }

          <div class="row-gap">
            <input type="text" id="expSearchInput" placeholder="${
              this.state.explorerMode === "wilayah" ? "Cari kode/nama SLS, desa, atau petugas..." : "Cari nama KRT, NKS, kode SLS..."
            }" value="${escapeHtml(this.state.explorerSearch)}" style="flex:1;" />
            <button type="button" class="btn btn-primary" id="${
              this.state.explorerMode === "wilayah" ? "btnLoadExplorer" : "btnSearchPaginated"
            }" ${this.state.explorerLoading ? "disabled" : ""}>
              ${this.state.explorerMode === "wilayah" ? ICONS.refresh(13) : ICONS.search(13)}
              <span>${this.state.explorerMode === "wilayah" ? "Muat" : "Cari"}</span>
            </button>
          </div>
        `
        }
      </div>

      ${this.state.explorerError ? `<div class="alert alert-err">${escapeHtml(this.state.explorerError)}</div>` : ""}

      <div id="explorerResultsArea"></div>
    `;

    this.shadow.getElementById("btnModeWilayah")?.addEventListener("click", () => {
      this.state.explorerMode = "wilayah";
      this.state.explorerError = null;
      this.renderActiveTab();
    });
    this.shadow.getElementById("btnModePag")?.addEventListener("click", () => {
      this.state.explorerMode = "paginated";
      this.state.explorerError = null;
      this.renderActiveTab();
    });
    this.shadow.getElementById("btnModeFasih")?.addEventListener("click", async () => {
      this.state.explorerMode = "fasih";
      this.state.explorerError = null;
      if (this.state.fasihSurveys.length === 0) {
        await this.loadFasihSurveysAndAutoMatch(false);
      } else {
        this.renderActiveTab();
      }
    });

    this.shadow.getElementById("btnMonFasihLogin")?.addEventListener("click", () => this.fasihApi.openLoginTab());
    this.shadow.getElementById("btnMonFasihCheck")?.addEventListener("click", () => this.refreshFasihSession());

    this.shadow.getElementById("cbMonitorFasih")?.addEventListener("change", async (e) => {
      this.state.includeFasih = e.target.checked;
      if (this.state.includeFasih && this.state.fasihSession?.active && this.state.fasihSurveys.length === 0) {
        await this.loadFasihSurveysAndAutoMatch(false);
      } else {
        this.renderActiveTab();
      }
    });

    this.shadow.getElementById("expTableSelect")?.addEventListener("change", (e) => {
      this.state.explorerTableId = e.target.value;
      this.state.explorerRowsByLevel = null;
      this.state.explorerPaginatedRows = null;
      this.state.explorerFasihAttached = false;
      this.renderActiveTab();
    });
    this.shadow.getElementById("expLevelSelect")?.addEventListener("change", (e) => {
      this.state.explorerLevelFilter = e.target.value;
      this.renderExplorerResults(selectedTable);
    });
    this.shadow.getElementById("expStatusSelect")?.addEventListener("change", async (e) => {
      this.state.explorerStatusFilter = e.target.value;
      if ((e.target.value === "fasih_has_reject" || e.target.value === "fasih_has_pending") && !this.state.includeFasih) {
        this.state.includeFasih = true;
        if (this.state.fasihSurveys.length === 0) {
          await this.loadFasihSurveysAndAutoMatch(false);
        } else {
          this.renderActiveTab();
        }
        return;
      }
      this.renderExplorerResults(selectedTable);
    });
    this.shadow.getElementById("expFasihStatusSelect")?.addEventListener("change", (e) => {
      this.state.explorerFasihStatusFilter = e.target.value;
      this.renderExplorerResults(selectedTable);
    });
    this.shadow.getElementById("expFasihTargetSelect")?.addEventListener("change", (e) => {
      this.state.explorerFasihTargetFilter = e.target.value;
      this.renderExplorerResults(selectedTable);
    });
    this.shadow.getElementById("expFasihSurveySelect")?.addEventListener("change", (e) => {
      this.state.explorerFasihSurveyFilter = e.target.value;
      this.renderExplorerResults(selectedTable);
    });
    this.shadow.getElementById("expPmlSelect")?.addEventListener("change", (e) => {
      this.state.explorerPmlFilter = e.target.value;
      this.renderExplorerResults(selectedTable);
    });
    this.shadow.getElementById("expPclSelect")?.addEventListener("change", (e) => {
      this.state.explorerPclFilter = e.target.value;
      this.renderExplorerResults(selectedTable);
    });
    this.shadow.getElementById("expSearchInput")?.addEventListener("input", (e) => {
      this.state.explorerSearch = e.target.value;
      this.renderExplorerResults(selectedTable);
    });

    this.shadow.getElementById("btnLoadExplorer")?.addEventListener("click", () => this.loadExplorerWilayah(selectedTable));
    this.shadow.getElementById("btnSearchPaginated")?.addEventListener("click", () => this.loadExplorerPaginated(selectedTable));
    this.shadow
      .getElementById("btnLoadFasihExplorer")
      ?.addEventListener("click", () => this.loadExplorerFasih(Boolean(this.state.fasihCache)));

    this.renderExplorerResults(selectedTable);
  }

  async loadExplorerWilayah(table) {
    if (!table || this.state.explorerLoading) return;
    this.state.explorerLoading = true;
    this.state.explorerError = null;
    this.renderActiveTab();

    try {
      const runner = new QueueRunner({
        concurrency: this.state.settings.concurrency,
        delayMs: this.state.settings.delayMs,
        maxRetries: this.state.settings.maxRetries
      });
      const supported = getSupportedLevels(table);
      const res = await crawlDrilldownTable({
        api: this.api,
        runner,
        table,
        filterDefs: this.state.bundle.filterDefs,
        filterValues: this.state.filterValues,
        selectedLevels: supported,
        skipEmpty: this.state.settings.skipEmpty
      });

      let fasihAttached = false;
      if (this.state.includeFasih) {
        const fasihData = await this.ensureFasihData({ forceRefresh: false });
        for (const lvl of supported) {
          if (Array.isArray(res.rowsByLevel[lvl]) && fasihData?.byLevel?.[lvl]) {
            res.rowsByLevel[lvl] = res.rowsByLevel[lvl].map((r) => attachFasihCountsToRow(r, fasihData.byLevel[lvl]));
          }
        }
        fasihAttached = true;
      }

      this.state.explorerRowsByLevel = res.rowsByLevel;
      this.state.explorerFasihAttached = fasihAttached;
    } catch (err) {
      this.state.explorerError = err.message;
    } finally {
      this.state.explorerLoading = false;
      this.renderActiveTab();
    }
  }

  async loadExplorerFasih(forceRefresh = false) {
    if (this.state.explorerLoading) return;
    this.state.explorerLoading = true;
    this.state.explorerError = null;
    this.renderActiveTab();

    try {
      await this.ensureFasihData({ forceRefresh });
    } catch (err) {
      this.state.explorerError = err.message;
    } finally {
      this.state.explorerLoading = false;
      this.renderActiveTab();
    }
  }

  async loadExplorerPaginated(table) {
    if (!table || this.state.explorerLoading) return;
    this.state.explorerLoading = true;
    this.state.explorerError = null;
    this.renderActiveTab();

    try {
      this.ensureRequiredFiltersForPaginated(table);
      const runner = new QueueRunner({
        concurrency: this.state.settings.concurrency,
        delayMs: this.state.settings.delayMs,
        maxRetries: this.state.settings.maxRetries
      });
      const res = await crawlPaginatedTable({
        api: this.api,
        runner,
        table,
        filterDefs: this.state.bundle.filterDefs,
        filterValues: this.state.filterValues,
        pageSize: this.state.settings.pageSize,
        search: this.state.explorerSearch.trim()
      });
      this.state.explorerPaginatedRows = res.rows;
    } catch (err) {
      this.state.explorerError = err.message;
    } finally {
      this.state.explorerLoading = false;
      this.renderActiveTab();
    }
  }

  renderExplorerFasihResults(area) {
    const fasihData = this.state.fasihCache?.data || null;
    if (!fasihData) {
      area.innerHTML = `<div class="muted" style="padding:4px 2px;">Klik Muat untuk mengambil status Open, Draft, Submit, dan Reject dari FASIH-SM.</div>`;
      return;
    }

    const statusTagClass = (bucket) => {
      if (bucket === "reject") return "tag-red";
      if (bucket === "draft") return "tag-amber";
      if (bucket === "submit") return "tag-blue";
      if (bucket === "completed") return "tag-green";
      return "tag-slate";
    };

    const allRecords = fasihData.records || [];
    const filtered = filterFasihRecords(allRecords, {
      search: this.state.explorerSearch,
      statusFilter: this.state.explorerFasihStatusFilter,
      targetFilter: this.state.explorerFasihTargetFilter,
      surveyFilter: this.state.explorerFasihSurveyFilter,
      pmlFilter: this.state.explorerPmlFilter,
      pclFilter: this.state.explorerPclFilter
    });

    const summary = { open: 0, draft: 0, submit: 0, reject: 0, completed: 0 };
    for (const r of filtered) {
      if (summary[r.status_bucket] !== undefined) summary[r.status_bucket] += 1;
    }
    const preview = filtered.slice(0, 150);

    area.innerHTML = `
      <div class="card">
        <div class="row-between">
          <span><strong>${filtered.length}</strong> / ${allRecords.length} dokumen</span>
          <button type="button" class="btn btn-primary btn-sm" id="btnExportExplorerFasih" ${filtered.length === 0 ? "disabled" : ""}>
            ${ICONS.download(12)}<span>Export (.xlsx)</span>
          </button>
        </div>
        <div class="fasih-summary-strip">
          <span class="fasih-stat-chip">Open: ${summary.open}</span>
          <span class="fasih-stat-chip draft">Draft: ${summary.draft}</span>
          <span class="fasih-stat-chip submit">Submit: ${summary.submit}</span>
          <span class="fasih-stat-chip reject">Reject: ${summary.reject}</span>
          <span class="fasih-stat-chip completed">Selesai: ${summary.completed}</span>
        </div>
        <div class="preview-table-wrap">
          <table class="preview-table">
            <thead>
              <tr>
                <th>Wilayah (SLS)</th>
                <th>Survei</th>
                <th>Kode Identitas</th>
                <th>Responden</th>
                <th>Jenis</th>
                <th>Status FASIH</th>
                <th>PML</th>
                <th>PCL</th>
                <th>Error / Catatan</th>
              </tr>
            </thead>
            <tbody>
              ${preview
                .map(
                  (r) => `
                <tr>
                  <td>
                    <div class="cell-wilayah">
                      <span class="cell-wilayah-name">${escapeHtml(r.nama_sls || r.nama_desa || "-")}</span>
                      <span class="cell-wilayah-code">${escapeHtml(r.kode_sls)}</span>
                    </div>
                  </td>
                  <td>${escapeHtml(r.survey_name)}</td>
                  <td>${escapeHtml(r.codeIdentity || "-")}</td>
                  <td>${escapeHtml(r.data1 || r.data8 || "-")}</td>
                  <td><span class="tag ${r.isTarget ? "tag-slate" : "tag-purple"}">${escapeHtml(r.is_target)}</span></td>
                  <td><span class="tag ${statusTagClass(r.status_bucket)}">${escapeHtml(r.assignmentStatusAlias)}</span></td>
                  <td>${escapeHtml(r.pml || "-")}</td>
                  <td>${escapeHtml(r.pcl || "-")}</td>
                  <td class="num">${r.sumError || 0} / ${r.sumRemark || 0}</td>
                </tr>`
                )
                .join("")}
            </tbody>
          </table>
        </div>
      </div>
    `;

    this.shadow.getElementById("btnExportExplorerFasih")?.addEventListener("click", async () => {
      const filteredFasih = {
        ...fasihData,
        records: filtered
      };
      const pkg = await packageExportResults([], {
        outputMode: "single_xlsx",
        includePercentages: this.state.settings.includePercentages,
        includeTotals: this.state.settings.includeTotals,
        includeInfoSheet: this.state.settings.includeInfoSheet,
        allocation: this.state.allocation,
        fasihData: filteredFasih,
        filterSummary: this.buildFilterSummaryList(),
        baseFilename: "SPKRT 2027 - Monitor FASIH-SM"
      });
      triggerFileDownload(pkg.bytes, pkg.mimeType, pkg.filename);
    });
  }

  renderExplorerResults(table) {
    const area = this.shadow.getElementById("explorerResultsArea");
    if (!area) return;

    if (this.state.explorerLoading) {
      const loadingTitle =
        this.state.explorerMode === "fasih"
          ? "Memuat status dokumen dari FASIH-SM..."
          : this.state.explorerMode === "wilayah"
          ? "Memuat data rekap wilayah..."
          : "Mencari daftar baris...";
      const loadingSub =
        this.state.explorerMode === "fasih"
          ? "Mengambil status Open, Draft, Submit, Reject, dan Selesai/Disetujui secara bertahap."
          : "Mengambil data dari server dashboard. Mohon tunggu sebentar.";
      area.innerHTML = `
        <div class="card loading-card">
          <div class="loading-title">${ICONS.refresh(14)}<span>${escapeHtml(loadingTitle)}</span></div>
          <div class="progress-bar-bg">
            <div class="progress-bar-fill indeterminate"></div>
          </div>
          <div class="muted">${escapeHtml(loadingSub)}</div>
        </div>
      `;
      return;
    }

    if (this.state.explorerMode === "fasih") {
      this.renderExplorerFasihResults(area);
      return;
    }

    if (!table) return;
    const alloc = this.state.allocation;

    if (this.state.explorerMode === "wilayah") {
      if (!this.state.explorerRowsByLevel) {
        area.innerHTML = `<div class="muted" style="padding:4px 2px;">Klik Muat untuk menampilkan data.</div>`;
        return;
      }
      const lvl = this.state.explorerLevelFilter;
      let rawRows = this.state.explorerRowsByLevel[lvl] || [];
      if (lvl === "sls" && alloc) {
        rawRows = rawRows.map((r) => attachOfficersToRow(r, alloc, "id_wilayah"));
      }
      const hasFasihCols = Boolean(this.state.explorerFasihAttached && rawRows.some((r) => r.fasih_total !== undefined));
      const filtered = filterExplorerRows(rawRows, table, {
        search: this.state.explorerSearch,
        statusMode: this.state.explorerStatusFilter,
        pmlFilter: lvl === "sls" ? this.state.explorerPmlFilter : "",
        pclFilter: lvl === "sls" ? this.state.explorerPclFilter : ""
      });
      const preview = filtered.slice(0, 150);
      const showOfficers = lvl === "sls" && Boolean(alloc);
      const fasihPreviewCols = hasFasihCols ? FASIH_METRIC_COLUMNS : [];

      area.innerHTML = `
        <div class="card">
          <div class="row-between">
            <div class="row-gap">
              <span><strong>${filtered.length}</strong> / ${rawRows.length} baris</span>
              <span class="tag tag-gold">${escapeHtml(LEVEL_LABELS[lvl])}</span>
            </div>
            <button type="button" class="btn btn-primary btn-sm" id="btnExportExplorer" ${filtered.length === 0 ? "disabled" : ""}>
              ${ICONS.download(12)}<span>Export (.xlsx)</span>
            </button>
          </div>
          <div class="preview-table-wrap">
            <table class="preview-table">
              <thead>
                <tr>
                  <th>Wilayah</th>
                  ${lvl === "sls" ? "<th>Desa</th><th>Kecamatan</th>" : lvl === "desa" ? "<th>Kecamatan</th>" : ""}
                  ${showOfficers ? "<th>PML</th><th>PCL</th>" : ""}
                  ${table.columns
                    .map((c) => `<th class="num">${escapeHtml(c.label)}${c.pctBaseKey ? " (%)" : ""}</th>`)
                    .join("")}
                  ${fasihPreviewCols.map((c) => `<th class="num">${escapeHtml(c.label)}</th>`).join("")}
                </tr>
              </thead>
              <tbody>
                ${preview
                  .map(
                    (r) => `
                  <tr>
                    <td>
                      <div class="cell-wilayah">
                        <span class="cell-wilayah-name">${escapeHtml(r.nama_wilayah)}</span>
                        <span class="cell-wilayah-code">${escapeHtml(r.id_wilayah)}</span>
                      </div>
                    </td>
                    ${
                      lvl === "sls"
                        ? `<td>${escapeHtml(r.nama_desa)}</td><td>${escapeHtml(r.nama_kec)}</td>`
                        : lvl === "desa"
                        ? `<td>${escapeHtml(r.nama_kec)}</td>`
                        : ""
                    }
                    ${showOfficers ? `<td>${escapeHtml(r.pml || "-")}</td><td>${escapeHtml(r.pcl || "-")}</td>` : ""}
                    ${table.columns
                      .map((c) => {
                        const val = r[c.key];
                        const pct = c.pctBaseKey ? r[`${c.key}__pct`] : null;
                        return `<td class="num">${val ?? "-"}${pct !== null && pct !== undefined ? ` <span class="muted">(${pct}%)</span>` : ""}</td>`;
                      })
                      .join("")}
                    ${fasihPreviewCols.map((c) => `<td class="num">${r[c.key] ?? 0}</td>`).join("")}
                  </tr>`
                  )
                  .join("")}
              </tbody>
            </table>
          </div>
        </div>
      `;

      this.shadow.getElementById("btnExportExplorer")?.addEventListener("click", async () => {
        const pkg = await packageExportResults(
          [{ type: "drilldown", table, levels: [lvl], rowsByLevel: { [lvl]: filtered } }],
          {
            outputMode: "single_xlsx",
            includePercentages: this.state.settings.includePercentages,
            includeTotals: this.state.settings.includeTotals,
            includeInfoSheet: this.state.settings.includeInfoSheet,
            allocation: alloc,
            fasihData: hasFasihCols ? this.state.fasihCache?.data : null,
            filterSummary: this.buildFilterSummaryList(),
            baseFilename: `SPKRT 2027 - Monitor ${sanitizeFilename(formatReadableTableTitle(table))} - ${LEVEL_LABELS[lvl]}`
          }
        );
        triggerFileDownload(pkg.bytes, pkg.mimeType, pkg.filename);
      });
    } else {
      let rows = this.state.explorerPaginatedRows;
      if (!rows) {
        area.innerHTML = `<div class="muted" style="padding:4px 2px;">Klik Cari untuk memuat daftar baris.</div>`;
        return;
      }
      if (alloc) {
        rows = rows.map((r) => attachOfficersToRow(r, alloc, "kode_sls"));
      }
      const filtered = filterExplorerRows(rows, table, {
        search: this.state.explorerSearch,
        pmlFilter: this.state.explorerPmlFilter,
        pclFilter: this.state.explorerPclFilter
      });
      const preview = filtered.slice(0, 150);
      const cols = table.columns.slice(0, 7);

      area.innerHTML = `
        <div class="card">
          <div class="row-between">
            <span><strong>${filtered.length}</strong> baris</span>
            <button type="button" class="btn btn-primary btn-sm" id="btnExportExplorerPag" ${filtered.length === 0 ? "disabled" : ""}>
              ${ICONS.download(12)}<span>Export (.xlsx)</span>
            </button>
          </div>
          <div class="preview-table-wrap">
            <table class="preview-table">
              <thead>
                <tr>
                  ${cols.map((c) => `<th>${escapeHtml(c.label)}</th>`).join("")}
                  ${alloc ? "<th>PML</th><th>PCL</th>" : ""}
                </tr>
              </thead>
              <tbody>
                ${preview
                  .map(
                    (r) => `<tr>
                    ${cols.map((c) => `<td>${escapeHtml(r[c.key] ?? "-")}</td>`).join("")}
                    ${alloc ? `<td>${escapeHtml(r.pml || "-")}</td><td>${escapeHtml(r.pcl || "-")}</td>` : ""}
                  </tr>`
                  )
                  .join("")}
              </tbody>
            </table>
          </div>
        </div>
      `;

      this.shadow.getElementById("btnExportExplorerPag")?.addEventListener("click", async () => {
        const pkg = await packageExportResults([{ type: "paginated", table, rows: filtered }], {
          outputMode: "single_xlsx",
          includePercentages: false,
          includeTotals: false,
          includeInfoSheet: this.state.settings.includeInfoSheet,
          allocation: alloc,
          filterSummary: this.buildFilterSummaryList(),
          baseFilename: `SPKRT 2027 - Cari ${sanitizeFilename(formatReadableTableTitle(table))}`
        });
        triggerFileDownload(pkg.bytes, pkg.mimeType, pkg.filename);
      });
    }
  }

  renderPresetsTab(body) {
    const bundle = this.state.bundle;
    const selectedTables = (bundle?.tables || []).filter((t) => this.state.selectedTableIds.has(t.id));

    body.innerHTML = `
      <div class="card" id="tourPresetCard">
        <div class="card-header">
          <span class="card-title">Simpan Preset</span>
        </div>
        <div class="row-gap">
          <input type="text" id="presetNameInput" placeholder="Nama preset..." style="flex:1;" />
          <button type="button" class="btn btn-primary" id="btnSavePreset" ${
            selectedTables.length === 0 && !this.state.includeFasih ? "disabled" : ""
          }>
            ${ICONS.bookmark(13)}<span>Simpan</span>
          </button>
        </div>
      </div>

      <div class="card">
        <div class="card-header">
          <span class="card-title">Preset Tersimpan (${this.state.presets.length})</span>
        </div>
        ${
          this.state.presets.length === 0
            ? `<div class="muted">Belum ada preset tersimpan.</div>`
            : this.state.presets
                .map(
                  (p) => `
              <div class="list-item">
                <div class="row-between">
                  <strong>${escapeHtml(p.name)}</strong>
                  <span class="tag tag-gold">${escapeHtml(p.layoutName || p.layoutSlug)}</span>
                </div>
                <div class="muted">${escapeHtml(p.tableTitles.join(" · "))}${p.includeFasih ? " + FASIH-SM" : ""}</div>
                <div class="row-gap">
                  <button type="button" class="btn btn-primary btn-sm" data-run-preset="${escapeHtml(p.id)}">${ICONS.play(11)}<span>Jalankan</span></button>
                  <button type="button" class="btn btn-secondary btn-sm" data-load-preset="${escapeHtml(p.id)}">Muat</button>
                  <button type="button" class="btn btn-danger btn-sm" data-del-preset="${escapeHtml(p.id)}">${ICONS.trash(11)}</button>
                </div>
              </div>`
                )
                .join("")
        }
      </div>

      <div class="card">
        <div class="card-header">
          <span class="card-title">Riwayat Unduhan</span>
          ${this.state.history.length > 0 ? `<button type="button" class="btn btn-secondary btn-sm" id="btnClearHistory">Bersihkan</button>` : ""}
        </div>
        ${
          this.state.history.length === 0
            ? `<div class="muted">Belum ada riwayat.</div>`
            : this.state.history
                .map(
                  (h) => `
              <div class="list-item">
                <div class="row-between">
                  <strong style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(h.filename)}</strong>
                  <span class="tag tag-green">${h.rows} baris</span>
                </div>
                <div class="muted">${escapeHtml(h.time)}</div>
              </div>`
                )
                .join("")
        }
      </div>
    `;

    this.shadow.getElementById("btnSavePreset")?.addEventListener("click", async () => {
      const nameEl = this.shadow.getElementById("presetNameInput");
      const name = nameEl?.value.trim() || `${bundle.layout.name} (${selectedTables.length} tabel)`;
      const preset = {
        id: `p_${Date.now()}`,
        name,
        layoutSlug: bundle.layout.slug,
        layoutName: bundle.layout.name,
        tableKeys: selectedTables.map((t) => t.tableKey),
        tableTitles: selectedTables.map((t) => t.title),
        levels: [...this.state.selectedLevels],
        includeRowDetail: this.state.includeRowDetail,
        outputMode: this.state.outputMode,
        includeFasih: Boolean(this.state.includeFasih),
        fasihTargets: (this.state.fasihSelectedTargets || []).map((t) => ({ ...t }))
      };
      this.state.presets = [preset, ...this.state.presets];
      await saveStorageState({ presets: this.state.presets });
      this.renderActiveTab();
    });

    this.shadow.querySelectorAll("[data-del-preset]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        this.state.presets = this.state.presets.filter((p) => p.id !== btn.dataset.delPreset);
        await saveStorageState({ presets: this.state.presets });
        this.renderActiveTab();
      });
    });

    this.shadow.querySelectorAll("[data-load-preset]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const preset = this.state.presets.find((p) => p.id === btn.dataset.loadPreset);
        if (preset) await this.applyPreset(preset, false);
      });
    });

    this.shadow.querySelectorAll("[data-run-preset]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const preset = this.state.presets.find((p) => p.id === btn.dataset.runPreset);
        if (preset) await this.applyPreset(preset, true);
      });
    });

    this.shadow.getElementById("btnClearHistory")?.addEventListener("click", async () => {
      this.state.history = [];
      await saveStorageState({ history: [] });
      this.renderActiveTab();
    });
  }

  async applyPreset(preset, runImmediately) {
    if (this.state.selectedSlug !== preset.layoutSlug) {
      await this.selectLayout(preset.layoutSlug, false);
    }
    const tables = this.state.bundle?.tables || [];
    const matched = tables.filter((t) => preset.tableKeys.includes(t.tableKey));
    this.state.selectedTableIds = new Set(matched.map((t) => t.id));
    this.state.selectedLevels = [...(preset.levels || ["kabupaten", "kecamatan", "desa", "sls"])];
    this.state.includeRowDetail = Boolean(preset.includeRowDetail);
    this.state.outputMode = preset.outputMode || "single_xlsx";
    this.state.includeFasih = Boolean(preset.includeFasih);
    if (Array.isArray(preset.fasihTargets) && preset.fasihTargets.length > 0) {
      this.state.fasihSelectedTargets = preset.fasihTargets.map((t) => ({ ...t }));
      this.state.fasihUserCustomized = true;
    }

    this.switchTab("export");

    if (runImmediately && (matched.length > 0 || this.state.includeFasih)) {
      await this.runExportFlow({
        tables: matched,
        levels: this.state.selectedLevels,
        includeRowDetail: this.state.includeRowDetail,
        outputMode: this.state.outputMode,
        includeFasih: this.state.includeFasih,
        fasihOnly: matched.length === 0 && this.state.includeFasih
      });
    }
  }

  renderSettingsTab(body) {
    const s = this.state.session;
    const fs = this.state.fasihSession;
    const st = this.state.settings;

    body.innerHTML = `
      <div class="card">
        <div class="card-header">
          <span class="card-title">Sesi Login DIP &amp; FASIH-SM</span>
          <div class="row-gap">
            <button type="button" class="btn btn-secondary btn-sm" id="btnCheckSession">${ICONS.refresh(12)}<span>Cek</span></button>
          </div>
        </div>
        ${
          s?.active
            ? `
          <div class="alert alert-ok">
            <div><strong>DIP User ID:</strong> ${escapeHtml(s.userId)}</div>
            <div><strong>Berlaku s.d.:</strong> ${escapeHtml(new Date(s.expiresAt).toLocaleString("id-ID"))} (${escapeHtml(
                formatDurationLeft(s.expiresAt)
              )})</div>
          </div>`
            : `<div class="alert alert-err">Sesi DIP BPS tidak aktif.</div>`
        }
        ${
          fs?.active
            ? `
          <div class="alert alert-ok">
            <div><strong>FASIH-SM:</strong> ${escapeHtml(fs.user?.fullname || fs.user?.username || "Aktif")}${
                fs.user?.email ? ` (${escapeHtml(fs.user.email)})` : ""
              }</div>
            ${fs.user?.regionId?.length ? `<div><strong>Wilayah Akun:</strong> ${escapeHtml(fs.user.regionId.join(", "))}</div>` : ""}
          </div>`
            : `<div class="alert alert-warn">
                <div><strong>FASIH-SM:</strong> Belum login (${escapeHtml(fs?.error || "tidak terhubung")})</div>
                <div style="margin-top:6px;">
                  <button type="button" class="btn btn-primary btn-sm" id="btnSetFasihLogin">Login FASIH-SM</button>
                </div>
               </div>`
        }
      </div>

      <div class="card" id="tourSettingsNoticeCard">
        <div class="card-header">
          <span class="card-title">Catatan Penggunaan</span>
        </div>
        <div class="alert alert-warn">
          <div><strong>Gunakan secara wajar dan bijak:</strong></div>
          <ul class="notice-list">
            <li>Setiap penarikan tetap mengirimkan permintaan data ke server <strong>DIP BPS</strong> dan <strong>FASIH-SM</strong>.</li>
            <li>Hindari menaikkan <em>Concurrency</em> terlalu tinggi atau mengekspor banyak tabel sekaligus pada jam sibuk.</li>
            <li>Hindari penarikan berulang kali dalam waktu singkat agar terhindar dari pembatasan akses sementara dari server.</li>
            <li>Manfaatkan cache sesi aktif di tab <strong>Monitor</strong> sebelum menekan <em>Tarik Ulang</em>.</li>
          </ul>
        </div>
      </div>

      <div class="card" id="tourSettingsSpeedCard">
        <div class="card-header">
          <span class="card-title">Pengaturan Kecepatan &amp; Sumber Data</span>
        </div>
        <div class="sub-label">Antrean Request DIP BPS</div>
        <div class="grid-2">
          <div>
            <label class="field-label">Concurrency (1–6)</label>
            <input type="number" id="setConcurrency" min="1" max="6" value="${st.concurrency}" />
          </div>
          <div>
            <label class="field-label">Jeda Request (ms)</label>
            <input type="number" id="setDelay" min="0" max="2000" step="50" value="${st.delayMs}" />
          </div>
          <div>
            <label class="field-label">Max Retry (0–6)</label>
            <input type="number" id="setRetries" min="0" max="6" value="${st.maxRetries}" />
          </div>
          <div>
            <label class="field-label">Page Size Baris (20–500)</label>
            <input type="number" id="setPageSize" min="20" max="500" step="20" value="${st.pageSize}" />
          </div>
        </div>

        <div class="sub-divider">
          <div class="sub-label" style="margin-bottom:6px;">Koneksi &amp; Filter FASIH-SM</div>
          <div class="grid-2">
            <div>
              <label class="field-label">Concurrency FASIH (1–4)</label>
              <input type="number" id="setFasihConcurrency" min="1" max="4" value="${st.fasihConcurrency}" />
            </div>
            <div>
              <label class="field-label">Jeda Request FASIH (ms)</label>
              <input type="number" id="setFasihDelay" min="100" max="3000" step="50" value="${st.fasihDelayMs}" />
            </div>
          </div>
          <div style="margin-top:8px;">
            <label class="field-label">Filter Target Assignment FASIH</label>
            <select id="setFasihTargetType">
              <option value="ALL" ${st.fasihFilterTargetType === "ALL" ? "selected" : ""}>ALL — Semua (termasuk rumah tangga baru / tambahan)</option>
              <option value="TARGET_ONLY" ${st.fasihFilterTargetType === "TARGET_ONLY" ? "selected" : ""}>TARGET_ONLY — Prelist target utama saja</option>
            </select>
          </div>
          <div class="toggle-list" style="margin-top:8px;">
            <label class="toggle-row">
              <span>Lengkapi nama petugas (PML/PCL) otomatis</span>
              <span class="toggle-switch">
                <input type="checkbox" id="setFasihResolveOfficers" ${st.fasihResolveOfficers ? "checked" : ""} />
                <span class="toggle-track"></span>
              </span>
            </label>
          </div>
        </div>
      </div>

      <div class="card">
        <div class="card-header">
          <span class="card-title">Tampilan Hasil Excel</span>
        </div>
        <div class="toggle-list">
          <label class="toggle-row">
            <span>Sertakan kolom persentase (%)</span>
            <span class="toggle-switch">
              <input type="checkbox" id="setPct" ${st.includePercentages ? "checked" : ""} />
              <span class="toggle-track"></span>
            </span>
          </label>
          <label class="toggle-row">
            <span>Tambahkan baris jumlah total</span>
            <span class="toggle-switch">
              <input type="checkbox" id="setTotals" ${st.includeTotals ? "checked" : ""} />
              <span class="toggle-track"></span>
            </span>
          </label>
          <label class="toggle-row">
            <span>Sertakan sheet Info Filter</span>
            <span class="toggle-switch">
              <input type="checkbox" id="setInfo" ${st.includeInfoSheet ? "checked" : ""} />
              <span class="toggle-track"></span>
            </span>
          </label>
        </div>
      </div>
    `;

    this.shadow.getElementById("btnCheckSession")?.addEventListener("click", async () => {
      await Promise.all([this.refreshSession(), this.refreshFasihSession()]);
    });
    this.shadow.getElementById("btnSetFasihLogin")?.addEventListener("click", () => this.fasihApi.openLoginTab());

    const bindNum = (id, key, min, max) => {
      this.shadow.getElementById(id)?.addEventListener("change", async (e) => {
        const val = Math.max(min, Math.min(max, Number(e.target.value) || min));
        this.state.settings[key] = val;
        await saveStorageState({ settings: this.state.settings });
      });
    };
    bindNum("setConcurrency", "concurrency", 1, 6);
    bindNum("setDelay", "delayMs", 0, 2000);
    bindNum("setRetries", "maxRetries", 0, 6);
    bindNum("setPageSize", "pageSize", 20, 500);
    bindNum("setFasihConcurrency", "fasihConcurrency", 1, 4);
    bindNum("setFasihDelay", "fasihDelayMs", 100, 3000);

    this.shadow.getElementById("setFasihTargetType")?.addEventListener("change", async (e) => {
      this.state.settings.fasihFilterTargetType = e.target.value === "TARGET_ONLY" ? "TARGET_ONLY" : "ALL";
      await saveStorageState({ settings: this.state.settings });
    });

    const bindBool = (id, key) => {
      this.shadow.getElementById(id)?.addEventListener("change", async (e) => {
        this.state.settings[key] = e.target.checked;
        await saveStorageState({ settings: this.state.settings });
      });
    };
    bindBool("setFasihResolveOfficers", "fasihResolveOfficers");
    bindBool("setPct", "includePercentages");
    bindBool("setTotals", "includeTotals");
    bindBool("setInfo", "includeInfoSheet");
  }

  startTour(stepIdx = 0) {
    if (!this.state.isOpen) return;
    if (stepIdx < 0 || stepIdx >= TOUR_STEPS.length) {
      this.endTour();
      return;
    }

    this.state.tourIndex = stepIdx;
    const step = TOUR_STEPS[stepIdx];
    if (this.state.activeTab !== step.tab) {
      this.switchTab(step.tab);
    }

    requestAnimationFrame(() => {
      const target = this.shadow.querySelector(step.selector);
      if (!target) {
        this.endTour();
        return;
      }
      target.scrollIntoView({ block: "center" });
      requestAnimationFrame(() => this.positionTourOverlay(target, step, stepIdx));
    });
  }

  positionTourOverlay(target, step, stepIdx) {
    const rect = target.getBoundingClientRect();
    const pad = 4;
    const spotTop = Math.max(4, rect.top - pad);
    const spotLeft = Math.max(4, rect.left - pad);
    const spotW = Math.min(window.innerWidth - 8, rect.width + pad * 2);
    const spotH = Math.min(window.innerHeight - 8, rect.height + pad * 2);

    this.els.tourLayer.classList.add("active");
    this.els.tourSpotlight.style.top = `${spotTop}px`;
    this.els.tourSpotlight.style.left = `${spotLeft}px`;
    this.els.tourSpotlight.style.width = `${spotW}px`;
    this.els.tourSpotlight.style.height = `${spotH}px`;

    const isLast = stepIdx === TOUR_STEPS.length - 1;
    this.els.tourPopover.innerHTML = `
      <div class="row-between">
        <span class="tour-step-badge">Panduan ${stepIdx + 1} / ${TOUR_STEPS.length}</span>
        <button type="button" class="btn btn-secondary btn-sm" id="tourSkip">Tutup</button>
      </div>
      <div class="tour-title">${escapeHtml(step.title)}</div>
      <div class="tour-text">${escapeHtml(step.text)}</div>
      <div class="row-between" style="margin-top:4px;">
        <button type="button" class="btn btn-secondary btn-sm" id="tourPrev" ${stepIdx === 0 ? "disabled" : ""}>Kembali</button>
        <button type="button" class="btn btn-primary btn-sm" id="tourNext">${isLast ? "Selesai" : "Lanjut"}</button>
      </div>
    `;

    // Position popover neatly below or above spotlight, aligned inside drawer
    const popH = 175;
    const popW = 310;
    const spaceBelow = window.innerHeight - (spotTop + spotH);
    const popTop = spaceBelow >= popH + 14 ? spotTop + spotH + 10 : Math.max(12, spotTop - popH - 10);
    const popLeft = Math.max(12, Math.min(window.innerWidth - popW - 14, spotLeft + spotW - popW));

    this.els.tourPopover.style.top = `${popTop}px`;
    this.els.tourPopover.style.left = `${popLeft}px`;

    this.shadow.getElementById("tourSkip")?.addEventListener("click", () => this.endTour());
    this.shadow.getElementById("tourPrev")?.addEventListener("click", () => this.startTour(stepIdx - 1));
    this.shadow.getElementById("tourNext")?.addEventListener("click", () => {
      if (isLast) this.endTour();
      else this.startTour(stepIdx + 1);
    });
  }

  endTour() {
    this.state.tourIndex = -1;
    this.els.tourLayer?.classList.remove("active");
  }
}

if (!window.__SPKRT_EXT_MANUAL_MOUNT__) {
  const app = new SpkrtExtensionApp();
  window.__SPKRT_EXT_APP__ = app;
}
