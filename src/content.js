import drawerCss from "./styles/drawer.css";
import { ICONS } from "./lib/icons.js";
import { DipApiClient, QueueRunner } from "./lib/api-client.js";
import {
  LEVEL_ORDER,
  LEVEL_LABELS,
  SchemaDiscoverer,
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
  skipEmpty: true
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
    selector: "#tourAllocCard",
    title: "Alokasi Petugas",
    text: "Unduh template, isi kolom PML dan PCL per ID SLS, lalu unggah agar sheet Progress_PCL dan Progress_PML terbentuk otomatis."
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
    text: "Muat data untuk memfilter wilayah belum selesai, mencari kode atau nama KRT, serta menyaring progres per PML dan PCL."
  },
  {
    tab: "presets",
    selector: "#tourPresetCard",
    title: "Preset 1-Klik",
    text: "Simpan susunan tabel dan level yang rutin dipakai agar unduhan berikutnya cukup satu klik."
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
  constructor({ apiClient = null, initialBundle = null, autoInit = true } = {}) {
    this.projectType = getProjectTypeFromUrl();
    this.api = apiClient || new DipApiClient({ baseUrl: window.location.origin });
    this.discoverer = new SchemaDiscoverer(this.api, this.projectType);

    this.state = {
      isOpen: false,
      isWide: false,
      activeTab: "export",
      loadingMeta: false,
      metaError: null,
      session: null,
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
      explorerPmlFilter: "",
      explorerPclFilter: "",
      explorerSearch: "",
      explorerRowsByLevel: null,
      explorerPaginatedRows: null,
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

    await this.refreshSession();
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
            <button type="button" class="session-pill" id="sessionPill" title="Periksa ulang sesi">
              <span class="dot"></span>
              <span id="sessionText">Sesi...</span>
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
        const left = formatDurationLeft(s.expiresAt);
        this.els.sessionText.textContent = left ? `Aktif · ${left}` : "Aktif";
        const minsLeft = s.expiresAt ? (new Date(s.expiresAt).getTime() - Date.now()) / 60000 : 999;
        this.els.sessionPill.className = minsLeft < 20 ? "session-pill warn" : "session-pill";
      } else {
        this.els.sessionText.textContent = "Sesi Habis";
        this.els.sessionPill.className = "session-pill err";
      }
    } catch {
      this.state.session = null;
      this.els.sessionText.textContent = "Belum Login";
      this.els.sessionPill.className = "session-pill err";
    }
    if (this.state.isOpen && this.state.activeTab === "settings") {
      this.renderActiveTab();
    }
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
                          <div class="table-item-title">${escapeHtml(t.title)}</div>
                          <div class="table-item-meta">
                            <span class="tag tag-gold">DS ${escapeHtml(t.dataSourceId)}</span>
                            ${
                              t.kind === "drilldown"
                                ? `<span class="tag tag-green">s.d. ${escapeHtml(maxLbl)}</span>`
                                : `<span class="tag tag-blue">Daftar Baris</span>`
                            }
                            ${t.rowDetailTable ? `<span class="tag">+ Daftar Ruta</span>` : ""}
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
                  <span>Sertakan Daftar Baris (Ruta)</span>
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
          this.state.isRunning || selectedTables.length === 0 ? "disabled" : ""
        }>
          ${ICONS.download(14)}
          <span>${this.state.isRunning ? "Memproses..." : `Download Excel (${selectedTables.length} Tabel)`}</span>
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
    if (!bundle) return;

    const tablesToRun = overrideConfig?.tables || bundle.tables.filter((t) => this.state.selectedTableIds.has(t.id));
    if (tablesToRun.length === 0) return;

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

    try {
      for (const table of tablesToRun) {
        if (table.kind === "drilldown") {
          const supported = getSupportedLevels(table);
          const effectiveLevels = supported.filter((l) => chosenLevels.includes(l));
          if (effectiveLevels.length === 0) {
            this.addLog("warn", `Melewati "${table.title}" (maks: ${LEVEL_LABELS[supported[supported.length - 1]]}).`);
            continue;
          }

          this.addLog("info", `Menarik ${table.title}...`);
          const res = await crawlDrilldownTable({
            api: this.api,
            runner,
            table,
            filterDefs: bundle.filterDefs,
            filterValues: this.state.filterValues,
            selectedLevels: effectiveLevels,
            skipEmpty: this.state.settings.skipEmpty,
            onProgress: (st) => {
              this.state.progress = { ...st, label: `${table.title} · ${st.currentLabel}` };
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
              title: `${table.rowDetailTable.label} (${table.tableKey})`,
              layoutName: table.layoutName,
              layoutSlug: table.layoutSlug,
              filterFields: table.filterFields,
              requiredFilterIds: []
            };
            this.addLog("info", `Menarik Daftar Baris (DS ${syntheticTable.dataSourceId})...`);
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
          this.addLog("info", `Menarik ${table.title}...`);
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

      if (results.length === 0) {
        throw new Error("Tidak ada data yang ditarik.");
      }

      this.state.progress.label = "Menyusun file...";
      this.updateProgressUi();

      const baseName =
        results.length === 1
          ? `SPKRT2027_${sanitizeFilename(results[0].table.tableKey)}`
          : `SPKRT2027_${sanitizeFilename(bundle.layout.slug)}`;

      const pkg = await packageExportResults(results, {
        outputMode,
        includePercentages: this.state.settings.includePercentages,
        includeTotals: this.state.settings.includeTotals,
        includeInfoSheet: this.state.settings.includeInfoSheet,
        filterSummary: this.buildFilterSummaryList(),
        allocation: this.state.allocation,
        baseFilename: baseName
      });

      triggerFileDownload(pkg.bytes, pkg.mimeType, pkg.filename);
      this.addLog("ok", `Selesai: ${pkg.filename} (${totalExportedRows} baris).`);

      const historyEntry = {
        id: Date.now(),
        filename: pkg.filename,
        time: new Date().toLocaleString("id-ID"),
        tables: results.map((r) => r.table.title),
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
    const pmlOptions = alloc?.pmlList || [];
    const pclOptions = alloc?.pclList || [];

    body.innerHTML = `
      <div class="card" id="tourMonitorCard">
        <div class="card-header">
          <span class="card-title">Pantau &amp; Cari</span>
          <div class="row-gap">
            <button type="button" class="btn btn-sm ${this.state.explorerMode === "wilayah" ? "btn-primary" : "btn-secondary"}" id="btnModeWilayah">Wilayah</button>
            <button type="button" class="btn btn-sm ${this.state.explorerMode === "paginated" ? "btn-primary" : "btn-secondary"}" id="btnModePag">Daftar Baris</button>
          </div>
        </div>

        ${
          activeTables.length === 0
            ? `<div class="muted">Tidak ada tabel bertipe ini pada tab aktif.</div>`
            : `
          <select id="expTableSelect">
            ${activeTables
              .map((t) => `<option value="${escapeHtml(t.id)}" ${t.id === selectedTable?.id ? "selected" : ""}>${escapeHtml(t.title)}</option>`)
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
                </select>
              </div>
            </div>`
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
              <span>${this.state.explorerLoading ? "Memuat..." : this.state.explorerMode === "wilayah" ? "Muat" : "Cari"}</span>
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
    this.shadow.getElementById("expTableSelect")?.addEventListener("change", (e) => {
      this.state.explorerTableId = e.target.value;
      this.state.explorerRowsByLevel = null;
      this.state.explorerPaginatedRows = null;
      this.renderActiveTab();
    });
    this.shadow.getElementById("expLevelSelect")?.addEventListener("change", (e) => {
      this.state.explorerLevelFilter = e.target.value;
      this.renderExplorerResults(selectedTable);
    });
    this.shadow.getElementById("expStatusSelect")?.addEventListener("change", (e) => {
      this.state.explorerStatusFilter = e.target.value;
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
      this.state.explorerRowsByLevel = res.rowsByLevel;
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

  renderExplorerResults(table) {
    const area = this.shadow.getElementById("explorerResultsArea");
    if (!area || !table) return;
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
      const filtered = filterExplorerRows(rawRows, table, {
        search: this.state.explorerSearch,
        statusMode: this.state.explorerStatusFilter,
        pmlFilter: lvl === "sls" ? this.state.explorerPmlFilter : "",
        pclFilter: lvl === "sls" ? this.state.explorerPclFilter : ""
      });
      const preview = filtered.slice(0, 150);
      const showOfficers = lvl === "sls" && Boolean(alloc);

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
            filterSummary: this.buildFilterSummaryList(),
            baseFilename: `SPKRT2027_Monitor_${table.tableKey}_${lvl}`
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
          baseFilename: `SPKRT2027_Cari_${table.tableKey}`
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
          <button type="button" class="btn btn-primary" id="btnSavePreset" ${selectedTables.length === 0 ? "disabled" : ""}>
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
                <div class="muted">${escapeHtml(p.tableTitles.join(" · "))}</div>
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
        outputMode: this.state.outputMode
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

    this.switchTab("export");

    if (runImmediately && matched.length > 0) {
      await this.runExportFlow({
        tables: matched,
        levels: this.state.selectedLevels,
        includeRowDetail: this.state.includeRowDetail,
        outputMode: this.state.outputMode
      });
    }
  }

  renderSettingsTab(body) {
    const s = this.state.session;
    const st = this.state.settings;

    body.innerHTML = `
      <div class="card">
        <div class="card-header">
          <span class="card-title">Sesi Login</span>
          <button type="button" class="btn btn-secondary btn-sm" id="btnCheckSession">${ICONS.refresh(12)}<span>Cek</span></button>
        </div>
        ${
          s?.active
            ? `
          <div class="alert alert-ok">
            <div><strong>User ID:</strong> ${escapeHtml(s.userId)}</div>
            <div><strong>Berlaku s.d.:</strong> ${escapeHtml(new Date(s.expiresAt).toLocaleString("id-ID"))} (${escapeHtml(
                formatDurationLeft(s.expiresAt)
              )})</div>
          </div>`
            : `<div class="alert alert-err">Sesi tidak aktif.</div>`
        }
      </div>

      <div class="card">
        <div class="card-header">
          <span class="card-title">Antrean Request</span>
        </div>
        <div class="grid-2">
          <div>
            <label class="field-label">Concurrency (1–6)</label>
            <input type="number" id="setConcurrency" min="1" max="6" value="${st.concurrency}" />
          </div>
          <div>
            <label class="field-label">Jeda (ms)</label>
            <input type="number" id="setDelay" min="0" max="2000" step="50" value="${st.delayMs}" />
          </div>
          <div>
            <label class="field-label">Max Retry</label>
            <input type="number" id="setRetries" min="0" max="6" value="${st.maxRetries}" />
          </div>
          <div>
            <label class="field-label">Page Size Baris</label>
            <input type="number" id="setPageSize" min="20" max="500" step="20" value="${st.pageSize}" />
          </div>
        </div>
      </div>

      <div class="card">
        <div class="card-header">
          <span class="card-title">Format Excel</span>
        </div>
        <div class="toggle-list">
          <label class="toggle-row">
            <span>Kolom persentase (%)</span>
            <span class="toggle-switch">
              <input type="checkbox" id="setPct" ${st.includePercentages ? "checked" : ""} />
              <span class="toggle-track"></span>
            </span>
          </label>
          <label class="toggle-row">
            <span>Baris total otomatis</span>
            <span class="toggle-switch">
              <input type="checkbox" id="setTotals" ${st.includeTotals ? "checked" : ""} />
              <span class="toggle-track"></span>
            </span>
          </label>
          <label class="toggle-row">
            <span>Sheet keterangan filter</span>
            <span class="toggle-switch">
              <input type="checkbox" id="setInfo" ${st.includeInfoSheet ? "checked" : ""} />
              <span class="toggle-track"></span>
            </span>
          </label>
        </div>
      </div>
    `;

    this.shadow.getElementById("btnCheckSession")?.addEventListener("click", () => this.refreshSession());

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

    const bindBool = (id, key) => {
      this.shadow.getElementById(id)?.addEventListener("change", async (e) => {
        this.state.settings[key] = e.target.checked;
        await saveStorageState({ settings: this.state.settings });
      });
    };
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
      target.scrollIntoView({ block: "nearest" });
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
