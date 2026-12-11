export const LEVEL_ORDER = ["provinsi", "kabupaten", "kecamatan", "desa", "sls"];

export const LEVEL_LABELS = {
  provinsi: "Provinsi",
  kabupaten: "Kab/Kota",
  kecamatan: "Kecamatan",
  desa: "Desa/Kelurahan",
  sls: "SLS"
};

export const LEVEL_SHEET_NAMES = {
  provinsi: "Provinsi",
  kabupaten: "Kab-Kota",
  kecamatan: "Kecamatan",
  desa: "Desa",
  sls: "SLS"
};

/**
 * Derive a clean, user-friendly table title without technical code prefixes.
 */
export function formatReadableTableTitle(tableOrTitle) {
  const raw =
    typeof tableOrTitle === "string"
      ? tableOrTitle
      : tableOrTitle?.title || tableOrTitle?.layoutName || "Data";
  let cleaned = String(raw || "Data").trim();
  const dotIdx = cleaned.indexOf("·");
  if (dotIdx > 0) {
    const prefix = cleaned.slice(0, dotIdx).trim();
    const suffix = cleaned.slice(dotIdx + 1).trim();
    if (suffix.length >= 4 && /[_]|upd-\d|^t_|^ds_/i.test(prefix)) {
      cleaned = suffix;
    }
  }
  return cleaned.replace(/_/g, " ").replace(/\s+/g, " ").trim() || "Data";
}

/**
 * Normalize a table definition (either from detail.sections or a direct table widget).
 */
export function normalizeTableConfig({
  rawProps,
  title,
  tableKey,
  layoutInfo,
  filterFields = null,
  description = "",
  widgetSlotId = null,
  widgetName = ""
}) {
  if (!rawProps || !rawProps.dataSourceId || !Array.isArray(rawProps.columns)) {
    return null;
  }

  const drilldown = rawProps.drilldown || null;
  let rowDetailTable = null;
  if (drilldown?.rowDetail?.table?.dataSourceId) {
    rowDetailTable = {
      dataSourceId: drilldown.rowDetail.table.dataSourceId,
      codeField: drilldown.rowDetail.codeField || "kode_sls",
      label: drilldown.rowDetail.label || "Daftar Rincian",
      columns: drilldown.rowDetail.table.columns || [],
      queryConfig: drilldown.rowDetail.table.queryConfig || { filters: [] }
    };
  }

  const kind = drilldown ? "drilldown" : "paginated";
  const maxLevel = drilldown?.maxLevel || (drilldown?.dataLevel?.key ?? "desa");
  const startLevel = drilldown?.startLevel || "provinsi";

  return {
    id: `${layoutInfo.slug}::${tableKey || rawProps.dataSourceId}::${title || widgetName}`,
    dedupeKey: `${tableKey || ""}::${rawProps.dataSourceId}::${title || ""}`,
    layoutSlug: layoutInfo.slug,
    layoutId: layoutInfo.id,
    layoutName: layoutInfo.name,
    tableKey: tableKey || `ds_${rawProps.dataSourceId}`,
    title: title || widgetName || `Tabel ${rawProps.dataSourceId}`,
    kind,
    dataSourceId: rawProps.dataSourceId,
    columns: rawProps.columns,
    drilldown: drilldown
      ? {
          codeField: drilldown.codeField || "kode_wilayah",
          startLevel,
          maxLevel,
          showCode: drilldown.showCode !== false,
          dataLevel: drilldown.dataLevel || null,
          rowDetail: drilldown.rowDetail || null
        }
      : null,
    rowDetailTable,
    queryConfig: rawProps.queryConfig || { filters: [] },
    filterFields: Array.isArray(filterFields) ? filterFields : null,
    requiredFilterIds: Array.isArray(rawProps.requiredFilterIds) ? rawProps.requiredFilterIds : [],
    footnote: rawProps.footnote || "",
    description: description || "",
    lastUpdatedField: rawProps.lastUpdatedField || "data_per",
    widgetSlotIds: widgetSlotId ? [widgetSlotId] : [],
    widgetNames: widgetName ? [widgetName] : []
  };
}

/**
 * Extract all unique exportable tables from a layout's widgets response.
 */
export function extractTablesFromWidgets(widgets, layoutInfo) {
  const byKey = new Map();
  const bySlot = new Map();

  function register(table, slotId) {
    if (!table) return;
    const existing = byKey.get(table.dedupeKey);
    let target = existing;
    if (existing) {
      if (slotId && !existing.widgetSlotIds.includes(slotId)) {
        existing.widgetSlotIds.push(slotId);
      }
      if (table.widgetNames[0] && !existing.widgetNames.includes(table.widgetNames[0])) {
        existing.widgetNames.push(table.widgetNames[0]);
      }
    } else {
      byKey.set(table.dedupeKey, table);
      target = table;
    }

    if (slotId) {
      const list = bySlot.get(slotId) || [];
      if (!list.some((t) => t.id === target.id)) {
        list.push(target);
      }
      bySlot.set(slotId, list);
    }
  }

  for (const w of widgets || []) {
    const slotId = w.i || w.widgetId;
    const wName = w.name || w.props?.title || w.widgetId || "";
    const detailDesc = w.props?.detail?.description || w.props?.metadata?.deskripsi || "";

    // 1. Detail modal sections
    const sections = w.props?.detail?.sections;
    if (Array.isArray(sections)) {
      for (const sec of sections) {
        if (sec?.type === "table" && sec.props) {
          const tbl = normalizeTableConfig({
            rawProps: sec.props,
            title: sec.title || wName,
            tableKey: sec.tableKey,
            layoutInfo,
            filterFields: sec.filterFields || null,
            description: detailDesc,
            widgetSlotId: slotId,
            widgetName: wName
          });
          register(tbl, slotId);
        }
      }
    }

    // 2. Direct table widgets (on layouts that place tables directly on the canvas)
    const comp = String(w.componentType || "").toLowerCase();
    if (comp.includes("table") && w.props?.dataSourceId && Array.isArray(w.props?.columns)) {
      const tbl = normalizeTableConfig({
        rawProps: w.props,
        title: w.props.title || wName,
        tableKey: w.props.tableKey || w.widgetId,
        layoutInfo,
        filterFields: w.props.filterFields || null,
        description: detailDesc,
        widgetSlotId: slotId,
        widgetName: wName
      });
      register(tbl, slotId);
    }
  }

  return {
    tables: [...byKey.values()],
    bySlot
  };
}

/**
 * Determine which levels are valid for a drilldown table (e.g. startLevel..maxLevel).
 */
export function getSupportedLevels(table) {
  if (!table || table.kind !== "drilldown" || !table.drilldown) return [];
  const startIdx = Math.max(0, LEVEL_ORDER.indexOf(table.drilldown.startLevel || "provinsi"));
  const maxIdx = Math.max(startIdx, LEVEL_ORDER.indexOf(table.drilldown.maxLevel || "desa"));
  return LEVEL_ORDER.slice(startIdx, maxIdx + 1);
}

/**
 * Build map-explorer indicators array from table column definitions.
 */
export function buildMapIndicators(table) {
  const codeField = table?.drilldown?.codeField || "kode_wilayah";
  return (table.columns || []).map((col, idx) => ({
    key: `c${idx}`,
    datasourceId: table.dataSourceId,
    codeField,
    agg: col.agg || "sum",
    valueField: col.key
  }));
}

/**
 * Resolve filter values from defaults, observed live page filters, and user overrides.
 */
export function resolveInitialFilterValues(filterDefs, observedMap = {}, overrides = {}) {
  const values = {};
  const sorted = [...(filterDefs || [])].sort((a, b) => (a.sortOrder ?? 0) - (b.sortOrder ?? 0));
  for (const f of sorted) {
    if (!f.isActive && f.isActive !== undefined) continue;
    const field = f.targetField;
    if (overrides && overrides[field] !== undefined) {
      values[field] = cloneVal(overrides[field]);
    } else if (observedMap && observedMap[field] !== undefined) {
      values[field] = normalizeFilterValue(f, observedMap[field]);
    } else if (f.defaultValue !== undefined && f.defaultValue !== null) {
      values[field] = normalizeFilterValue(f, f.defaultValue);
    } else {
      values[field] = f.type === "multi_select" ? [] : "";
    }
  }
  return values;
}

function cloneVal(v) {
  return Array.isArray(v) ? [...v] : v;
}

function normalizeFilterValue(filterDef, raw) {
  if (filterDef.type === "multi_select") {
    if (Array.isArray(raw)) return raw.map((x) => String(x));
    if (raw === null || raw === undefined || raw === "") return [];
    return [String(raw)];
  }
  if (Array.isArray(raw)) return raw.length > 0 ? String(raw[0]) : "";
  return raw;
}

/**
 * Build API filter array combining layout filter definitions and table's static queryConfig filters.
 */
export function buildApiFilters(filterDefs, filterValues, table = null) {
  const allowedFields = table?.filterFields ? new Set(table.filterFields) : null;
  const staticFilters = Array.isArray(table?.queryConfig?.filters) ? table.queryConfig.filters : [];
  const staticFields = new Set(staticFilters.map((sf) => sf.field));

  const out = [...staticFilters];
  const sorted = [...(filterDefs || [])].sort((a, b) => (a.sortOrder ?? 0) - (b.sortOrder ?? 0));

  for (const f of sorted) {
    if (f.isActive === false) continue;
    const field = f.targetField;
    if (allowedFields && !allowedFields.has(field)) continue;
    if (staticFields.has(field)) continue;

    const val = filterValues?.[field];
    if (val === undefined || val === null || val === "") continue;
    if (Array.isArray(val) && val.length === 0) continue;

    if (f.type === "multi_select") {
      out.push({
        field,
        operator: "IN",
        value: Array.isArray(val) ? val.map(String) : [String(val)]
      });
    } else {
      // Preserve number type if options/default suggest numeric (e.g. tahun: 2027)
      const isNum = typeof f.defaultValue === "number" && /^\d+$/.test(String(val));
      out.push({
        field,
        operator: "=",
        value: isNum ? Number(val) : val
      });
    }
  }

  return out;
}

/**
 * Fetch all layout metadata, widgets, and filter definitions+options with caching.
 */
export class SchemaDiscoverer {
  constructor(api, projectType = "skprt2027") {
    this.api = api;
    this.projectType = projectType;
    this.layoutsCache = null;
    this.widgetsCache = new Map();
    this.filtersCache = new Map();
    this.optionsCache = new Map();
  }

  clearCache() {
    this.layoutsCache = null;
    this.widgetsCache.clear();
    this.filtersCache.clear();
    this.optionsCache.clear();
  }

  async getLayouts(force = false) {
    if (!force && this.layoutsCache) return this.layoutsCache;
    const layouts = await this.api.getLayouts(this.projectType);
    this.layoutsCache = [...(layouts || [])].sort((a, b) => (a.navOrder ?? 999) - (b.navOrder ?? 999));
    return this.layoutsCache;
  }

  async getLayoutBundle(slug, force = false) {
    const layouts = await this.getLayouts(force);
    const layoutInfo = layouts.find((l) => l.slug === slug) || layouts.find((l) => l.isDefault) || layouts[0];
    if (!layoutInfo) throw new Error("Tidak ada layout dashboard yang ditemukan.");

    let extracted = !force ? this.widgetsCache.get(layoutInfo.slug) : null;
    if (!extracted) {
      const widgets = await this.api.getWidgets(layoutInfo.slug, this.projectType);
      extracted = extractTablesFromWidgets(widgets, layoutInfo);
      this.widgetsCache.set(layoutInfo.slug, extracted);
    }

    let filterDefs = !force ? this.filtersCache.get(layoutInfo.id) : null;
    if (!filterDefs) {
      filterDefs = await this.api.getLayoutFilters(layoutInfo.id);
      filterDefs = [...(filterDefs || [])].sort((a, b) => (a.sortOrder ?? 0) - (b.sortOrder ?? 0));
      this.filtersCache.set(layoutInfo.id, filterDefs);
    }

    return {
      layout: layoutInfo,
      tables: extracted.tables,
      tablesBySlot: extracted.bySlot,
      filterDefs
    };
  }

  /**
   * Resolve options for every filter in sequence (handling dependsOnFilterIds).
   */
  async resolveAllFilterOptions(filterDefs, currentValues) {
    const byId = new Map((filterDefs || []).map((f) => [f.id, f]));
    const optionsByField = {};

    for (const f of filterDefs || []) {
      if (f.isActive === false) continue;
      const deps = {};
      for (const depId of f.dependsOnFilterIds || []) {
        const depFilter = byId.get(depId);
        if (!depFilter) continue;
        const val = currentValues?.[depFilter.targetField];
        if (val !== undefined && val !== null && val !== "" && !(Array.isArray(val) && val.length === 0)) {
          deps[depFilter.targetField] = typeof depFilter.defaultValue === "number" && /^\d+$/.test(String(val)) ? Number(val) : val;
        }
      }

      const cacheKey = `${f.id}::${JSON.stringify(deps)}`;
      let opts = this.optionsCache.get(cacheKey);
      if (!opts) {
        try {
          const res = await this.api.getFilterOptions(f.id, deps);
          opts = Array.isArray(res?.options) ? res.options : [];
          this.optionsCache.set(cacheKey, opts);
        } catch {
          opts = [];
        }
      }
      optionsByField[f.targetField] = opts;
    }

    return optionsByField;
  }
}
