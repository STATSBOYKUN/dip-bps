import {
  LEVEL_ORDER,
  LEVEL_LABELS,
  buildApiFilters,
  buildMapIndicators,
  getSupportedLevels
} from "./schema-discoverer.js";

function isRowEmpty(row, colCount) {
  for (let i = 0; i < colCount; i += 1) {
    const val = row[`v_c${i}`];
    if (val !== null && val !== undefined) return false;
  }
  return true;
}

function passesWilayahFilter(level, idWilayah, filterValues) {
  if (!filterValues) return true;
  if (level === "provinsi" && Array.isArray(filterValues.kode_prov) && filterValues.kode_prov.length > 0) {
    return filterValues.kode_prov.includes(String(idWilayah));
  }
  if (level === "kabupaten" && Array.isArray(filterValues.kode_kab) && filterValues.kode_kab.length > 0) {
    return filterValues.kode_kab.includes(String(idWilayah));
  }
  return true;
}

function buildLineagePatch(level, idWilayah, namaWilayah) {
  switch (level) {
    case "provinsi":
      return { kode_prov: String(idWilayah), nama_prov: namaWilayah || "" };
    case "kabupaten":
      return { kode_kab: String(idWilayah), nama_kab: namaWilayah || "" };
    case "kecamatan":
      return { kode_kec: String(idWilayah), nama_kec: namaWilayah || "" };
    case "desa":
      return { kode_desa: String(idWilayah), nama_desa: namaWilayah || "" };
    case "sls":
      return { kode_sls: String(idWilayah), nama_sls: namaWilayah || "" };
    default:
      return {};
  }
}

export function computeRowPercentage(rowObj, col) {
  if (!col.pctBaseKey) return null;
  const val = rowObj[col.key];
  const base = rowObj[col.pctBaseKey];
  if (val === null || val === undefined || base === null || base === undefined || Number(base) === 0) {
    return null;
  }
  return Number(((Number(val) / Number(base)) * 100).toFixed(2));
}

/**
 * Crawl a hierarchical drilldown table (map-explorer) recursively across selected levels.
 */
export async function crawlDrilldownTable({
  api,
  runner,
  table,
  filterDefs,
  filterValues,
  selectedLevels,
  skipEmpty = true,
  onProgress = null
}) {
  const supported = getSupportedLevels(table);
  if (supported.length === 0) {
    throw new Error(`Tabel "${table.title}" tidak memiliki konfigurasi drilldown.`);
  }

  const levelsToInclude = supported.filter((lvl) => selectedLevels.includes(lvl));
  if (levelsToInclude.length === 0) {
    throw new Error(`Pilih minimal satu level wilayah yang didukung (maksimal: ${LEVEL_LABELS[supported[supported.length - 1]]}).`);
  }

  const deepestLevel = levelsToInclude[levelsToInclude.length - 1];
  const deepestIdx = supported.indexOf(deepestLevel);
  const indicators = buildMapIndicators(table);
  const apiFilters = buildApiFilters(filterDefs, filterValues, table);
  const maxLevel = table.drilldown.maxLevel || supported[supported.length - 1];
  const dataLevel = table.drilldown.dataLevel || null;

  const rowsByLevel = {};
  for (const lvl of levelsToInclude) {
    rowsByLevel[lvl] = [];
  }

  const stats = {
    requestsDone: 0,
    requestsQueued: 1,
    rowsCollected: 0,
    currentLabel: "Memulai..."
  };

  const emitProgress = () => {
    onProgress?.({ ...stats });
  };

  emitProgress();

  const initialTask = {
    level: supported[0],
    parentCode: "",
    codeLen: supported[0] === "sls" ? 16 : null,
    lineage: {}
  };

  await runner.processDynamic([initialTask], async (task, enqueue) => {
    const levelIdx = supported.indexOf(task.level);
    const label = `${LEVEL_LABELS[task.level] || task.level}${task.parentCode ? ` (${task.parentCode})` : ""}`;

    const res = await runner.runWithRetry(
      (signal) =>
        api.getMapExplorer(
          {
            level: task.level,
            parent: task.parentCode,
            maxLevel,
            dataLevel,
            codeLen: task.codeLen,
            indicators,
            filters: apiFilters
          },
          signal
        ),
      label
    );

    stats.requestsDone += 1;
    const rawRows = Array.isArray(res?.rows) ? res.rows : [];
    const nextCodeLen = res?.meta?.nextCodeLen || null;

    for (const r of rawRows) {
      if (!passesWilayahFilter(task.level, r.id_wilayah, filterValues)) {
        continue;
      }
      const empty = isRowEmpty(r, table.columns.length);
      if (skipEmpty && empty && !r.has_children) {
        continue;
      }

      const patch = buildLineagePatch(task.level, r.id_wilayah, r.nama_wilayah);
      const nextLineage = { ...task.lineage, ...patch };

      if (levelsToInclude.includes(task.level)) {
        const enriched = {
          id_wilayah: String(r.id_wilayah),
          nama_wilayah: r.nama_wilayah || "",
          ...nextLineage
        };
        table.columns.forEach((col, idx) => {
          const v = r[`v_c${idx}`];
          enriched[col.key] = v !== undefined ? v : null;
        });
        table.columns.forEach((col) => {
          if (col.pctBaseKey) {
            enriched[`${col.key}__pct`] = computeRowPercentage(enriched, col);
          }
        });
        rowsByLevel[task.level].push(enriched);
        stats.rowsCollected += 1;
      }

      if (levelIdx < deepestIdx && r.has_children) {
        const nextLevel = supported[levelIdx + 1];
        const childCodeLen = nextCodeLen || (nextLevel === "sls" ? 16 : null);
        stats.requestsQueued += 1;
        enqueue({
          level: nextLevel,
          parentCode: String(r.id_wilayah),
          codeLen: childCodeLen,
          lineage: nextLineage
        });
      }
    }

    stats.currentLabel = `${LEVEL_LABELS[task.level]} · ${stats.requestsDone}/${stats.requestsQueued} req · ${stats.rowsCollected} baris`;
    emitProgress();
  });

  // Deterministic ascending sort by region code per level
  for (const lvl of levelsToInclude) {
    rowsByLevel[lvl].sort((a, b) => String(a.id_wilayah).localeCompare(String(b.id_wilayah)));
  }

  return {
    table,
    levels: levelsToInclude,
    rowsByLevel,
    apiFilters,
    stats
  };
}

/**
 * Crawl all pages of a paginated table (/api/generic/table-data).
 */
export async function crawlPaginatedTable({
  api,
  runner,
  table,
  filterDefs,
  filterValues,
  pageSize = 200,
  search = "",
  extraFilters = [],
  onProgress = null
}) {
  const baseFilters = buildApiFilters(filterDefs, filterValues, table);
  const filters = [...baseFilters, ...extraFilters];
  const queryConfig = {
    filters,
    orderBy: table.queryConfig?.orderBy || "",
    orderDir: table.queryConfig?.orderDir || "ASC"
  };

  const stats = {
    requestsDone: 0,
    requestsQueued: 1,
    rowsCollected: 0,
    totalServerRows: 0,
    currentLabel: `Memuat halaman 1 (${table.title})...`
  };
  onProgress?.({ ...stats });

  const firstRes = await runner.runWithRetry(
    (signal) =>
      api.getTableData(
        {
          datasourceId: table.dataSourceId,
          page: 1,
          pageSize,
          search,
          sort: "",
          dir: "asc",
          queryConfig
        },
        signal
      ),
    `${table.title} hal 1`
  );

  const totalPages = Math.max(1, Number(firstRes?.totalPages) || 1);
  const totalRows = Number(firstRes?.total) || (firstRes?.data?.length || 0);
  const effectivePageSize = Number(firstRes?.pageSize) || pageSize;
  const pagesData = new Array(totalPages);
  pagesData[0] = Array.isArray(firstRes?.data) ? firstRes.data : [];

  stats.requestsDone = 1;
  stats.requestsQueued = totalPages;
  stats.totalServerRows = totalRows;
  stats.rowsCollected = pagesData[0].length;
  stats.currentLabel = `${table.title}: hal 1/${totalPages} (${stats.rowsCollected}/${totalRows} baris)`;
  onProgress?.({ ...stats });

  if (totalPages > 1) {
    const remainingPages = [];
    for (let p = 2; p <= totalPages; p += 1) {
      remainingPages.push(p);
    }

    await runner.processDynamic(remainingPages, async (pageNum) => {
      const res = await runner.runWithRetry(
        (signal) =>
          api.getTableData(
            {
              datasourceId: table.dataSourceId,
              page: pageNum,
              pageSize: effectivePageSize,
              search,
              sort: "",
              dir: "asc",
              queryConfig
            },
            signal
          ),
        `${table.title} hal ${pageNum}/${totalPages}`
      );
      const chunk = Array.isArray(res?.data) ? res.data : [];
      pagesData[pageNum - 1] = chunk;
      stats.requestsDone += 1;
      stats.rowsCollected += chunk.length;
      stats.currentLabel = `${table.title}: hal ${stats.requestsDone}/${totalPages} (${stats.rowsCollected}/${totalRows} baris)`;
      onProgress?.({ ...stats });
    });
  }

  const rows = pagesData.flat().filter(Boolean);
  let latestDataPer = null;
  for (const r of rows) {
    if (r?.data_per && (!latestDataPer || r.data_per > latestDataPer)) {
      latestDataPer = r.data_per;
    }
  }

  return {
    table,
    rows,
    totalServerRows: totalRows,
    latestDataPer,
    apiFilters: filters,
    stats
  };
}

/**
 * Filter crawled rows in-memory for Global Search & Monitoring tab.
 */
export function filterExplorerRows(
  rows,
  table,
  { search = "", statusMode = "all", pctColumnKey = null, pmlFilter = "", pclFilter = "" } = {}
) {
  const q = String(search || "").trim().toLowerCase();
  const targetPctCol =
    (pctColumnKey && table.columns.find((c) => c.key === pctColumnKey)) ||
    table.columns.find((c) => c.pctBaseKey && /selesai|eligible|clean/i.test(c.key)) ||
    table.columns.find((c) => c.pctBaseKey) ||
    null;

  return (rows || []).filter((row) => {
    if (pmlFilter && String(row.pml || "") !== pmlFilter) return false;
    if (pclFilter && String(row.pcl || "") !== pclFilter) return false;

    if (q) {
      const hay = [
        row.id_wilayah,
        row.nama_wilayah,
        row.kode_prov,
        row.nama_prov,
        row.kode_kab,
        row.nama_kab,
        row.kode_kec,
        row.nama_kec,
        row.kode_desa,
        row.nama_desa,
        row.kode_sls,
        row.nama_sls,
        row.pml,
        row.pcl
      ]
        .filter(Boolean)
        .join(" ")
        .toLowerCase();
      if (!hay.includes(q)) return false;
    }

    if (statusMode === "incomplete" && targetPctCol) {
      const pct = row[`${targetPctCol.key}__pct`];
      return pct === null || pct === undefined || pct < 100;
    }
    if (statusMode === "zero" && targetPctCol) {
      const pct = row[`${targetPctCol.key}__pct`];
      const val = row[targetPctCol.key];
      return pct === 0 || val === 0;
    }
    if (statusMode === "has_belum") {
      const belumCol = table.columns.find((c) => /belum|tidak_eligible|error|anomali/i.test(c.key));
      if (belumCol) return Number(row[belumCol.key] || 0) > 0;
    }
    if (statusMode === "fasih_has_reject") {
      return Number(row.fasih_reject || 0) > 0;
    }
    if (statusMode === "fasih_has_pending") {
      return Number(row.fasih_open || 0) + Number(row.fasih_draft || 0) > 0;
    }
    return true;
  });
}

export function getLevelSortWeight(level) {
  return LEVEL_ORDER.indexOf(level);
}
