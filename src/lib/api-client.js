/**
 * Rate-limited async queue with pause, resume, cancellation, and retries.
 */
export class QueueRunner {
  constructor({ concurrency = 3, delayMs = 100, maxRetries = 3, onProgress = null, onLog = null } = {}) {
    this.concurrency = Math.max(1, Math.min(6, Number(concurrency) || 3));
    this.delayMs = Math.max(0, Number(delayMs) || 0);
    this.maxRetries = Math.max(0, Number(maxRetries) || 0);
    this.onProgress = onProgress;
    this.onLog = onLog;
    this.paused = false;
    this.cancelled = false;
    this.abortController = new AbortController();
    this._pauseWaiters = [];
  }

  get signal() {
    return this.abortController.signal;
  }

  pause() {
    this.paused = true;
    this.onLog?.("info", "Proses dijeda oleh pengguna.");
  }

  resume() {
    this.paused = false;
    this.onLog?.("info", "Proses dilanjutkan.");
    while (this._pauseWaiters.length > 0) {
      const resolve = this._pauseWaiters.shift();
      resolve();
    }
  }

  cancel() {
    this.cancelled = true;
    this.paused = false;
    while (this._pauseWaiters.length > 0) {
      const resolve = this._pauseWaiters.shift();
      resolve();
    }
    this.abortController.abort(new Error("Dibatalkan oleh pengguna"));
    this.onLog?.("warn", "Proses dibatalkan oleh pengguna.");
  }

  async waitIfPaused() {
    if (this.cancelled) throw new Error("Dibatalkan oleh pengguna");
    if (!this.paused) return;
    await new Promise((resolve) => this._pauseWaiters.push(resolve));
    if (this.cancelled) throw new Error("Dibatalkan oleh pengguna");
  }

  async sleep(ms) {
    if (ms <= 0) return;
    await new Promise((resolve, reject) => {
      const timer = setTimeout(resolve, ms);
      this.signal.addEventListener(
        "abort",
        () => {
          clearTimeout(timer);
          reject(new Error("Dibatalkan oleh pengguna"));
        },
        { once: true }
      );
    });
  }

  async runWithRetry(fn, label = "request") {
    let attempt = 0;
    while (true) {
      await this.waitIfPaused();
      try {
        const result = await fn(this.signal);
        if (this.delayMs > 0) {
          await this.sleep(this.delayMs);
        }
        return result;
      } catch (err) {
        if (this.cancelled || this.signal.aborted) {
          throw err;
        }
        if (err?.fatal) {
          throw err;
        }
        attempt += 1;
        if (attempt > this.maxRetries) {
          this.onLog?.("error", `Gagal (${label}) setelah ${this.maxRetries}x retry: ${err.message}`);
          throw err;
        }
        const retryAfterMs = Number(err?.retryAfterMs);
        const backoffMs =
          err?.status === 429
            ? Math.min(30000, !Number.isNaN(retryAfterMs) && retryAfterMs > 0 ? retryAfterMs : 5000 * attempt)
            : Math.min(4000, 400 * Math.pow(2, attempt - 1));
        this.onLog?.("warn", `Retry ${attempt}/${this.maxRetries} untuk ${label} (${err.message})`);
        await this.sleep(backoffMs);
      }
    }
  }

  /**
   * Run dynamic queue where tasks can enqueue child tasks.
   */
  async processDynamic(initialItems, workerFn) {
    const queue = [...initialItems];
    let active = 0;
    let fatalError = null;

    return new Promise((resolve, reject) => {
      const enqueue = (item) => {
        if (!this.cancelled && !fatalError) {
          queue.push(item);
          pump();
        }
      };

      const pump = () => {
        if (fatalError) {
          if (active === 0) reject(fatalError);
          return;
        }
        if (this.cancelled) {
          if (active === 0) reject(new Error("Dibatalkan oleh pengguna"));
          return;
        }
        if (queue.length === 0 && active === 0) {
          resolve();
          return;
        }
        while (active < this.concurrency && queue.length > 0 && !this.cancelled && !fatalError) {
          const item = queue.shift();
          active += 1;
          Promise.resolve()
            .then(() => workerFn(item, enqueue))
            .catch((err) => {
              if (!fatalError) fatalError = err;
            })
            .finally(() => {
              active -= 1;
              pump();
            });
        }
      };

      pump();
    });
  }
}

/**
 * API client for dip.bps.go.id using the browser's authenticated session cookies.
 */
export class DipApiClient {
  constructor({ baseUrl = "https://dip.bps.go.id", fetchImpl = null } = {}) {
    this.baseUrl = baseUrl.replace(/\/$/, "");
    this.fetchImpl = fetchImpl || ((url, init) => globalThis.fetch(url, init));
  }

  async requestJson(path, params = null, { signal = null } = {}) {
    const url = new URL(path, this.baseUrl);
    if (params) {
      for (const [key, val] of Object.entries(params)) {
        if (val === undefined || val === null) continue;
        url.searchParams.set(key, typeof val === "string" ? val : JSON.stringify(val));
      }
    }

    const res = await this.fetchImpl(url.toString(), {
      method: "GET",
      credentials: "include",
      headers: {
        Accept: "application/json"
      },
      signal
    });

    if (res.status === 401 || res.status === 403) {
      const err = new Error(`Akses ditolak / sesi login habis (HTTP ${res.status}). Silakan login ulang di DIP BPS.`);
      err.status = res.status;
      err.fatal = true;
      throw err;
    }

    if (!res.ok) {
      const text = await res.text().catch(() => "");
      const err = new Error(`HTTP ${res.status} pada ${url.pathname}: ${text.slice(0, 160)}`);
      err.status = res.status;
      if (res.status >= 400 && res.status < 500 && res.status !== 429) {
        err.fatal = true;
      }
      throw err;
    }

    return res.json();
  }

  getSession(signal = null) {
    return this.requestJson("/api/me/session", null, { signal });
  }

  getLayouts(projectType = "skprt2027", signal = null) {
    return this.requestJson("/api/layouts", { projectType }, { signal });
  }

  getWidgets(slug, projectType = "skprt2027", signal = null) {
    return this.requestJson("/api/widgets", { slug, projectType }, { signal });
  }

  getWidgetDefs(ids, signal = null) {
    const joined = Array.isArray(ids) ? ids.join(",") : String(ids || "");
    return this.requestJson("/api/widget-defs", { ids: joined }, { signal });
  }

  getLayoutFilters(layoutId, signal = null) {
    return this.requestJson(`/api/filters/${encodeURIComponent(layoutId)}`, null, { signal });
  }

  getFilterOptions(filterId, deps = null, signal = null) {
    const params = deps && Object.keys(deps).length > 0 ? { deps } : null;
    return this.requestJson(`/api/filters/options/${encodeURIComponent(filterId)}`, params, { signal });
  }

  getMapExplorer(
    { level, parent = "", maxLevel, dataLevel = null, codeLen = null, indicators, filters = [] },
    signal = null
  ) {
    const params = {
      level,
      parent: parent ?? "",
      format: "rows",
      maxLevel
    };
    if (dataLevel) params.dataLevel = dataLevel;
    if (codeLen) params.codeLen = String(codeLen);
    params.indicators = indicators;
    params.filters = filters;
    return this.requestJson("/api/generic/map-explorer", params, { signal });
  }

  getTableData(
    { datasourceId, page = 1, pageSize = 200, search = "", sort = "", dir = "asc", queryConfig = {} },
    signal = null
  ) {
    return this.requestJson(
      "/api/generic/table-data",
      {
        datasourceId: String(datasourceId),
        page: String(page),
        pageSize: String(pageSize),
        search: search ?? "",
        sort: sort ?? "",
        dir: dir ?? "asc",
        queryConfig
      },
      { signal }
    );
  }

  getChartData({ datasourceId, queryConfig = {} }, signal = null) {
    return this.requestJson(
      "/api/generic/chart-data",
      {
        datasourceId: String(datasourceId),
        queryConfig
      },
      { signal }
    );
  }
}
