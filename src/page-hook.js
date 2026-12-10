(() => {
  if (window.__SPKRT_EXT_HOOKED__) return;
  window.__SPKRT_EXT_HOOKED__ = true;

  const CHANNEL = "SPKRT_EXT_PAGE_EVENT";

  function emit(type, payload) {
    try {
      window.postMessage({ source: CHANNEL, type, payload }, window.location.origin);
    } catch {
      // Ignore postMessage failure in restricted frames
    }
  }

  function safeParseJson(raw) {
    if (!raw || typeof raw !== "string") return null;
    try {
      return JSON.parse(raw);
    } catch {
      return null;
    }
  }

  function inspectRequest(rawUrl, init) {
    if (!rawUrl || typeof rawUrl !== "string") return;
    let url;
    try {
      url = new URL(rawUrl, window.location.origin);
    } catch {
      return;
    }
    if (url.origin !== window.location.origin || !url.pathname.startsWith("/api/")) return;

    if (url.pathname === "/api/widgets") {
      const slug = url.searchParams.get("slug");
      const projectType = url.searchParams.get("projectType");
      if (slug) emit("layout_changed", { slug, projectType });
      return;
    }

    if (url.pathname === "/api/system/log" && init && typeof init.body === "string") {
      const body = safeParseJson(init.body);
      if (body?.type === "view_layout" && typeof body.path === "string" && body.path.startsWith("/layout/")) {
        emit("layout_changed", { slug: body.path.replace("/layout/", "") });
      } else if (body?.type === "click_widget" && typeof body.path === "string") {
        const slotId = body.path.replace("/action/click-widget/", "");
        emit("widget_clicked", { slotId });
      }
      return;
    }

    if (
      url.pathname === "/api/generic/chart-data" ||
      url.pathname === "/api/generic/table-data" ||
      url.pathname === "/api/generic/map-explorer" ||
      url.pathname === "/api/generic/map-drill"
    ) {
      const qc = safeParseJson(url.searchParams.get("queryConfig"));
      const directFilters = safeParseJson(url.searchParams.get("filters"));
      const filters = Array.isArray(qc?.filters) ? qc.filters : Array.isArray(directFilters) ? directFilters : null;
      if (filters && filters.length > 0) {
        emit("filters_observed", {
          endpoint: url.pathname,
          datasourceId: url.searchParams.get("datasourceId"),
          filters
        });
      }
    }
  }

  const origFetch = window.fetch;
  if (typeof origFetch === "function") {
    window.fetch = function patchedFetch(input, init) {
      try {
        const rawUrl = typeof input === "string" ? input : input instanceof Request ? input.url : String(input || "");
        inspectRequest(rawUrl, init);
      } catch {
        // Never interfere with host app fetch
      }
      return origFetch.apply(this, arguments);
    };
  }
})();
