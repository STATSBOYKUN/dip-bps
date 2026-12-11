import ExcelJS from "exceljs";
import JSZip from "jszip";
import { LEVEL_LABELS, LEVEL_SHEET_NAMES, formatReadableTableTitle } from "./schema-discoverer.js";
import {
  FASIH_METRIC_COLUMNS,
  attachFasihCountsToRow
} from "./fasih-crawler.js";
import {
  attachOfficersToRow,
  buildOfficerProgressDatasets,
  getOfficerExtraColumns
} from "./officer-allocation.js";

const HEADER_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFA67C00" } };
const SUBHEADER_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FF8C6800" } };
const TOTAL_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFEF3C7" } };
const ZEBRA_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFBEB" } };
const HEADER_FONT = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
const TOTAL_FONT = { name: "Calibri", size: 11, bold: true, color: { argb: "FF1F2937" } };
const BODY_FONT = { name: "Calibri", size: 10.5, color: { argb: "FF1F2937" } };
const THIN_BORDER = {
  top: { style: "thin", color: { argb: "FFD1D5DB" } },
  left: { style: "thin", color: { argb: "FFD1D5DB" } },
  bottom: { style: "thin", color: { argb: "FFD1D5DB" } },
  right: { style: "thin", color: { argb: "FFD1D5DB" } }
};

export function sanitizeFilename(name) {
  return String(name || "Ekspor")
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, "-")
    .replace(/_/g, " ")
    .replace(/\s+/g, " ")
    .replace(/\s*-\s*-\s*/g, " - ")
    .replace(/^[-\s]+|[-\s]+$/g, "")
    .slice(0, 120) || "Ekspor";
}

export function sanitizeSheetName(rawName, usedNames = new Set()) {
  let base = String(rawName || "Sheet")
    .replace(/[:\\/?*\[\]]/g, "-")
    .replace(/_/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 31)
    .replace(/[-\s]+$/g, "") || "Sheet";

  let candidate = base;
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = `-${counter}`;
    candidate = base.slice(0, 31 - suffix.length).replace(/[-\s]+$/g, "") + suffix;
    counter += 1;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

/**
 * Build a readable Excel sheet name (<=31 chars) without technical code prefixes.
 */
export function buildCompactSheetName(table, suffixLabel, prefixSheet = false) {
  if (!prefixSheet) return suffixLabel;
  const cleanTitle = formatReadableTableTitle(table);
  const sep = " - ";
  const maxPrefix = Math.max(4, 31 - suffixLabel.length - sep.length);
  let prefix = cleanTitle;
  if (prefix.length > maxPrefix) {
    const words = prefix.slice(0, maxPrefix).trim();
    const lastSpace = words.lastIndexOf(" ");
    prefix = lastSpace >= Math.ceil(maxPrefix * 0.55) ? words.slice(0, lastSpace).trim() : words;
  }
  prefix = prefix.replace(/[-\s]+$/g, "") || "Tabel";
  return `${prefix}${sep}${suffixLabel}`;
}

export function colIndexToLetter(index1Based) {
  let col = "";
  let n = index1Based;
  while (n > 0) {
    const rem = (n - 1) % 26;
    col = String.fromCharCode(65 + rem) + col;
    n = Math.floor((n - 1) / 26);
  }
  return col;
}

export function getHierarchyColumnsForLevel(level) {
  const cols = [{ key: "kode_prov", label: "Kode Prov", isCode: true }, { key: "nama_prov", label: "Provinsi" }];
  if (level === "provinsi") return cols;
  cols.push({ key: "kode_kab", label: "Kode Kab/Kota", isCode: true }, { key: "nama_kab", label: "Kab/Kota" });
  if (level === "kabupaten") return cols;
  cols.push({ key: "kode_kec", label: "Kode Kecamatan", isCode: true }, { key: "nama_kec", label: "Kecamatan" });
  if (level === "kecamatan") return cols;
  cols.push({ key: "kode_desa", label: "Kode Desa", isCode: true }, { key: "nama_desa", label: "Desa/Kelurahan" });
  if (level === "desa") return cols;
  cols.push({ key: "kode_sls", label: "Kode SLS", isCode: true }, { key: "nama_sls", label: "SLS" });
  return cols;
}

export function expandTableColumns(tableColumns, { includePercentages = true } = {}) {
  const cols = [];
  for (const col of tableColumns || []) {
    const isCode = /kode|nik|nks|no_kk|telepon|hp/i.test(col.key) || col.type === "string";
    cols.push({
      key: col.key,
      label: col.label || col.key,
      type: col.type || "number",
      group: col.group || null,
      agg: col.agg || "sum",
      isCode: isCode && col.type !== "number"
    });
    if (includePercentages && col.pctBaseKey) {
      cols.push({
        key: `${col.key}__pct`,
        label: `${col.label || col.key} (%)`,
        type: "percent",
        group: col.group || null,
        isPct: true,
        pctNumeratorKey: col.key,
        pctDenominatorKey: col.pctBaseKey
      });
    }
  }
  return cols;
}

function isCodeLikeColumn(col) {
  return Boolean(col.isCode || (col.type !== "number" && /kode|nik|nks/i.test(col.key)));
}

function applyCellFormat(cell, col, val) {
  cell.font = BODY_FONT;
  cell.border = THIN_BORDER;

  if (isCodeLikeColumn(col)) {
    cell.value = val === null || val === undefined ? "" : String(val);
    cell.numFmt = "@";
    cell.alignment = { vertical: "middle", horizontal: "left" };
    return;
  }

  if (col.isPct || col.type === "percent") {
    cell.value = val === null || val === undefined || Number.isNaN(Number(val)) ? null : Number(val);
    cell.numFmt = "0.00";
    cell.alignment = { vertical: "middle", horizontal: "right" };
    return;
  }

  if (col.type === "number" || col.type === "currency") {
    const num = val === null || val === undefined || val === "" ? null : Number(val);
    cell.value = num !== null && !Number.isNaN(num) ? num : null;
    cell.numFmt = col.type === "currency" ? "#,##0" : Number.isInteger(num) ? "#,##0" : "#,##0.##";
    cell.alignment = { vertical: "middle", horizontal: "right" };
    return;
  }

  cell.value = val === null || val === undefined ? "" : String(val);
  cell.alignment = { vertical: "middle", horizontal: "left" };
}

function writeStyledHeaders(ws, allColumns) {
  const hasGroups = allColumns.some((c) => Boolean(c.group));
  const totalCols = allColumns.length;

  if (!hasGroups) {
    const headerRow = ws.getRow(1);
    headerRow.height = 24;
    allColumns.forEach((col, i) => {
      const cell = headerRow.getCell(i + 1);
      cell.value = col.label;
      cell.font = HEADER_FONT;
      cell.fill = HEADER_FILL;
      cell.border = THIN_BORDER;
      cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
    });
    ws.views = [{ state: "frozen", ySplit: 1 }];
    ws.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: 1, column: totalCols }
    };
    return 1;
  }

  const row1 = ws.getRow(1);
  const row2 = ws.getRow(2);
  row1.height = 22;
  row2.height = 22;

  let i = 0;
  while (i < totalCols) {
    const col = allColumns[i];
    if (!col.group) {
      const c1 = row1.getCell(i + 1);
      const c2 = row2.getCell(i + 1);
      c1.value = col.label;
      c1.font = HEADER_FONT;
      c1.fill = HEADER_FILL;
      c1.border = THIN_BORDER;
      c1.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
      c2.fill = HEADER_FILL;
      c2.border = THIN_BORDER;
      ws.mergeCells(1, i + 1, 2, i + 1);
      i += 1;
    } else {
      const groupName = col.group;
      let end = i;
      while (end + 1 < totalCols && allColumns[end + 1].group === groupName) {
        end += 1;
      }
      for (let k = i; k <= end; k += 1) {
        const c1 = row1.getCell(k + 1);
        c1.value = k === i ? groupName : null;
        c1.font = HEADER_FONT;
        c1.fill = HEADER_FILL;
        c1.border = THIN_BORDER;
        c1.alignment = { vertical: "middle", horizontal: "center", wrapText: true };

        const c2 = row2.getCell(k + 1);
        c2.value = allColumns[k].label;
        c2.font = HEADER_FONT;
        c2.fill = SUBHEADER_FILL;
        c2.border = THIN_BORDER;
        c2.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
      }
      if (end > i) {
        ws.mergeCells(1, i + 1, 1, end + 1);
      }
      i = end + 1;
    }
  }

  ws.views = [{ state: "frozen", ySplit: 2 }];
  ws.autoFilter = {
    from: { row: 2, column: 1 },
    to: { row: 2, column: totalCols }
  };
  return 2;
}

function autoFitColumns(ws, allColumns, rows, headerRowCount) {
  allColumns.forEach((col, idx) => {
    let maxLen = String(col.label || "").length;
    const sampleLimit = Math.min(rows.length, 300);
    for (let r = 0; r < sampleLimit; r += 1) {
      const raw = rows[r]?.[col.key];
      if (raw !== null && raw !== undefined) {
        const strLen = String(raw).length;
        if (strLen > maxLen) maxLen = strLen;
      }
    }
    const minW = col.isCode ? 15 : col.type === "number" || col.type === "currency" || col.isPct ? 12 : 12;
    const maxW = col.type === "string" && !col.isCode ? 42 : 30;
    ws.getColumn(idx + 1).width = Math.max(minW, Math.min(maxW, maxLen + 4));
  });
  if (headerRowCount === 2) {
    ws.getRow(1).commit?.();
    ws.getRow(2).commit?.();
  }
}

export function appendTableSheet(
  workbook,
  usedSheetNames,
  { sheetName, hierarchyCols = [], metricCols = [], rows = [], includeTotals = true }
) {
  const safeName = sanitizeSheetName(sheetName, usedSheetNames);
  const ws = workbook.addWorksheet(safeName);
  const allColumns = [...hierarchyCols, ...metricCols];
  const colIndexByKey = new Map(allColumns.map((c, idx) => [c.key, idx + 1]));

  const headerRows = writeStyledHeaders(ws, allColumns);
  const firstDataRow = headerRows + 1;

  rows.forEach((rowObj, rIdx) => {
    const excelRow = ws.getRow(firstDataRow + rIdx);
    excelRow.height = 19;
    allColumns.forEach((col, cIdx) => {
      const cell = excelRow.getCell(cIdx + 1);
      applyCellFormat(cell, col, rowObj[col.key]);
      if (rIdx % 2 === 1) {
        cell.fill = ZEBRA_FILL;
      }
    });
  });

  if (includeTotals && rows.length > 0 && metricCols.some((c) => c.type === "number" || c.type === "currency")) {
    const lastDataRow = firstDataRow + rows.length - 1;
    const totalRowNum = lastDataRow + 1;
    const totalRow = ws.getRow(totalRowNum);
    totalRow.height = 22;

    const labelColIdx = hierarchyCols.length > 0 ? hierarchyCols.length : 1;

    allColumns.forEach((col, cIdx) => {
      const cell = totalRow.getCell(cIdx + 1);
      cell.font = TOTAL_FONT;
      cell.fill = TOTAL_FILL;
      cell.border = THIN_BORDER;

      if (cIdx + 1 === labelColIdx) {
        cell.value = "TOTAL";
        cell.alignment = { vertical: "middle", horizontal: "left" };
      } else if (col.isPct && col.pctNumeratorKey && col.pctDenominatorKey) {
        const numIdx = colIndexByKey.get(col.pctNumeratorKey);
        const denIdx = colIndexByKey.get(col.pctDenominatorKey);
        if (numIdx && denIdx) {
          const numL = colIndexToLetter(numIdx);
          const denL = colIndexToLetter(denIdx);
          cell.value = { formula: `IF(${denL}${totalRowNum}>0,${numL}${totalRowNum}/${denL}${totalRowNum}*100,0)` };
          cell.numFmt = "0.00";
          cell.alignment = { vertical: "middle", horizontal: "right" };
        }
      } else if ((col.type === "number" || col.type === "currency") && !col.isCode) {
        const colL = colIndexToLetter(cIdx + 1);
        const fn = col.agg === "avg" ? "AVERAGE" : "SUM";
        cell.value = { formula: `${fn}(${colL}${firstDataRow}:${colL}${lastDataRow})` };
        cell.numFmt = "#,##0";
        cell.alignment = { vertical: "middle", horizontal: "right" };
      } else {
        cell.value = "";
      }
    });
  }

  autoFitColumns(ws, allColumns, rows, headerRows);
  return ws;
}

export function appendInfoSheet(workbook, usedSheetNames, metaEntries) {
  const safeName = sanitizeSheetName("Info Filter", usedSheetNames);
  const ws = workbook.addWorksheet(safeName);
  ws.columns = [
    { header: "Keterangan", key: "k", width: 28 },
    { header: "Nilai", key: "v", width: 80 }
  ];
  const hRow = ws.getRow(1);
  hRow.height = 24;
  hRow.eachCell((cell) => {
    cell.font = HEADER_FONT;
    cell.fill = HEADER_FILL;
    cell.border = THIN_BORDER;
    cell.alignment = { vertical: "middle", horizontal: "left" };
  });

  metaEntries.forEach(([k, v], idx) => {
    const valStr = v === null || v === undefined ? "" : String(v);
    const row = ws.getRow(idx + 2);
    const estLines = Math.max(1, Math.ceil(valStr.length / 72), valStr.split("\n").length);
    row.height = Math.min(90, Math.max(20, estLines * 15 + 4));

    row.getCell(1).value = String(k);
    row.getCell(1).font = { ...BODY_FONT, bold: true };
    row.getCell(1).border = THIN_BORDER;
    row.getCell(1).alignment = { vertical: "top", horizontal: "left" };

    row.getCell(2).value = valStr;
    row.getCell(2).font = BODY_FONT;
    row.getCell(2).border = THIN_BORDER;
    row.getCell(2).alignment = { vertical: "top", horizontal: "left", wrapText: true };
  });

  return ws;
}

function buildInfoEntries(results, filterSummary, fasihData = null) {
  const exportedAt = new Date().toLocaleString("id-ID", { dateStyle: "full", timeStyle: "medium" });
  const entries = [
    ["Sumber", fasihData ? "Dashboard SPKRT 2027 (dip.bps.go.id) + FASIH-SM (fasih-sm.bps.go.id)" : "Dashboard SPKRT 2027 (dip.bps.go.id)"],
    ["Waktu Export", exportedAt]
  ];
  if (filterSummary && filterSummary.length > 0) {
    filterSummary.forEach(([label, val]) => entries.push([`Filter · ${label}`, val]));
  }
  if (fasihData?.targets?.length > 0) {
    const tgtDesc = fasihData.targets
      .map((t) => `${t.surveyName} (${t.periodName}): ${t.fetchedCount} baris`)
      .join(" | ");
    entries.push(["FASIH-SM · Survei & Periode", tgtDesc]);
    const targetLabel =
      fasihData.filterTargetType === "TARGET_ONLY"
        ? "Rumah Tangga Target Utama Saja"
        : "Semua Rumah Tangga (Target + Baru/Tambahan)";
    entries.push(["FASIH-SM · Cakupan Data", targetLabel]);
    if (fasihData.mismatches?.length > 0) {
      entries.push(["FASIH-SM · Peringatan", fasihData.mismatches.map((m) => m.message).join("\n")]);
    }
  }
  results.forEach((item, idx) => {
    const prefix = results.length > 1 ? `Tabel #${idx + 1} · ` : "";
    entries.push([`${prefix}Judul Tabel`, formatReadableTableTitle(item.table)]);
    entries.push([`${prefix}Tab Dashboard`, item.table.layoutName || "-"]);
    if (item.latestDataPer) {
      entries.push([`${prefix}Update Data Server`, item.latestDataPer]);
    }
    if (item.table.footnote) {
      entries.push([`${prefix}Catatan`, item.table.footnote]);
    }
  });
  return entries;
}

function resolveFasihDataColumns(fasihData, rows) {
  const custom = Array.isArray(fasihData?.customDataColumns) ? fasihData.customDataColumns : [];
  if (custom.length > 0) {
    return custom.map((c) => ({ key: c.key, label: c.columnName || c.key, type: "string" }));
  }
  const cols = [];
  for (let i = 1; i <= 10; i += 1) {
    const k = `data${i}`;
    if ((rows || []).some((r) => r[k] !== "" && r[k] !== null && r[k] !== undefined)) {
      cols.push({ key: k, label: `Data ${i}`, type: "string" });
    }
  }
  return cols;
}

function appendFasihDaftarSheet(wb, usedNames, fasihData, { records = null, allocation = null } = {}) {
  const srcRows = records || fasihData?.records || [];
  if (srcRows.length === 0) return;

  const enrichedRows = allocation
    ? srcRows.map((r) => {
        const allocRow = attachOfficersToRow(r, allocation, "kode_sls");
        return {
          ...allocRow,
          pml: r.pml && r.pml !== "-" ? r.pml : allocRow.pml || "-",
          pcl: r.pcl && r.pcl !== "-" ? r.pcl : allocRow.pcl || "-"
        };
      })
    : srcRows;

  const dataCols = resolveFasihDataColumns(fasihData, enrichedRows);
  const cols = [
    { key: "survey_name", label: "Survei FASIH", type: "string" },
    { key: "period_name", label: "Periode", type: "string" },
    { key: "kode_kec", label: "Kode Kec", type: "string", isCode: true },
    { key: "nama_kec", label: "Kecamatan", type: "string" },
    { key: "kode_desa", label: "Kode Desa", type: "string", isCode: true },
    { key: "nama_desa", label: "Desa/Kelurahan", type: "string" },
    { key: "kode_sls", label: "Kode SLS", type: "string", isCode: true },
    { key: "nama_sls", label: "SLS", type: "string" },
    { key: "id", label: "ID Dokumen", type: "string", isCode: true },
    { key: "codeIdentity", label: "Kode Identitas", type: "string", isCode: true },
    { key: "is_target", label: "Cakupan", type: "string" },
    { key: "assignmentStatusAlias", label: "Status Detail", type: "string" },
    { key: "status_kategori", label: "Status", type: "string" },
    ...dataCols,
    { key: "pml", label: "PML", type: "string" },
    { key: "pcl", label: "PCL", type: "string" },
    { key: "currentUserFullname", label: "Petugas Aktif", type: "string" },
    { key: "currentUserSurveyRoleName", label: "Peran Aktif", type: "string" },
    { key: "sumError", label: "Jumlah Error", type: "number" },
    { key: "sumRemark", label: "Jumlah Catatan", type: "number" },
    { key: "sumClean", label: "Jumlah Bersih", type: "number" },
    { key: "dateModified", label: "Terakhir Diubah", type: "string" }
  ];

  appendTableSheet(wb, usedNames, {
    sheetName: "Daftar FASIH",
    hierarchyCols: [],
    metricCols: cols,
    rows: enrichedRows,
    includeTotals: false
  });
}

function buildStandaloneFasihResults(fasihData) {
  const rowsByLevel = { kabupaten: [], kecamatan: [], desa: [], sls: [] };
  const seen = {
    kabupaten: new Map(),
    kecamatan: new Map(),
    desa: new Map(),
    sls: new Map()
  };

  for (const r of fasihData?.records || []) {
    if (r.kode_kab && !seen.kabupaten.has(r.kode_kab)) {
      seen.kabupaten.set(r.kode_kab, {
        id_wilayah: r.kode_kab,
        nama_wilayah: r.nama_kab || r.kode_kab,
        kode_prov: r.kode_prov,
        nama_prov: r.nama_prov,
        kode_kab: r.kode_kab,
        nama_kab: r.nama_kab
      });
    }
    if (r.kode_kec && !seen.kecamatan.has(r.kode_kec)) {
      seen.kecamatan.set(r.kode_kec, {
        id_wilayah: r.kode_kec,
        nama_wilayah: r.nama_kec || r.kode_kec,
        kode_prov: r.kode_prov,
        nama_prov: r.nama_prov,
        kode_kab: r.kode_kab,
        nama_kab: r.nama_kab,
        kode_kec: r.kode_kec,
        nama_kec: r.nama_kec
      });
    }
    if (r.kode_desa && !seen.desa.has(r.kode_desa)) {
      seen.desa.set(r.kode_desa, {
        id_wilayah: r.kode_desa,
        nama_wilayah: r.nama_desa || r.kode_desa,
        kode_prov: r.kode_prov,
        nama_prov: r.nama_prov,
        kode_kab: r.kode_kab,
        nama_kab: r.nama_kab,
        kode_kec: r.kode_kec,
        nama_kec: r.nama_kec,
        kode_desa: r.kode_desa,
        nama_desa: r.nama_desa
      });
    }
    if (r.kode_sls && !seen.sls.has(r.kode_sls)) {
      seen.sls.set(r.kode_sls, {
        id_wilayah: r.kode_sls,
        nama_wilayah: r.nama_sls || r.kode_sls,
        kode_prov: r.kode_prov,
        nama_prov: r.nama_prov,
        kode_kab: r.kode_kab,
        nama_kab: r.nama_kab,
        kode_kec: r.kode_kec,
        nama_kec: r.nama_kec,
        kode_desa: r.kode_desa,
        nama_desa: r.nama_desa,
        kode_sls: r.kode_sls,
        nama_sls: r.nama_sls
      });
    }
  }

  for (const lvl of Object.keys(rowsByLevel)) {
    rowsByLevel[lvl] = [...seen[lvl].values()].sort((a, b) =>
      String(a.id_wilayah).localeCompare(String(b.id_wilayah))
    );
  }

  const activeLevels = Object.keys(rowsByLevel).filter((lvl) => rowsByLevel[lvl].length > 0);
  if (activeLevels.length === 0) return [];

  return [
    {
      type: "drilldown",
      table: {
        tableKey: "FASIH_SM",
        title: "Rekap Status FASIH-SM",
        layoutName: "FASIH-SM",
        layoutSlug: "fasih-sm",
        dataSourceId: "fasih-sm",
        isFasihStandalone: true,
        columns: FASIH_METRIC_COLUMNS
      },
      levels: activeLevels,
      rowsByLevel
    }
  ];
}

function appendResultToWorkbook(
  wb,
  usedNames,
  result,
  { prefixSheet = false, includePercentages = true, includeTotals = true, allocation = null, fasihData = null }
) {
  const extraOfficerCols = allocation ? getOfficerExtraColumns(allocation) : [];
  const hasFasih = Boolean(fasihData?.byLevel);
  const fasihMetricCols = hasFasih ? expandTableColumns(FASIH_METRIC_COLUMNS, { includePercentages }) : [];

  if (result.type === "drilldown") {
    const baseMetricCols = expandTableColumns(result.table.columns, { includePercentages });
    for (const lvl of result.levels) {
      const hCols = getHierarchyColumnsForLevel(lvl);
      let rows = result.rowsByLevel[lvl] || [];
      let metricCols = result.table.isFasihStandalone || !hasFasih ? baseMetricCols : [...baseMetricCols, ...fasihMetricCols];
      if (hasFasih) {
        rows = rows.map((r) => attachFasihCountsToRow(r, fasihData.byLevel[lvl]));
      }
      if (lvl === "sls" && allocation) {
        rows = rows.map((r) => attachOfficersToRow(r, allocation, "id_wilayah"));
        metricCols = [...extraOfficerCols, ...metricCols];
      }
      const levelLabel = LEVEL_SHEET_NAMES[lvl] || LEVEL_LABELS[lvl] || lvl;
      const sheetBase = buildCompactSheetName(result.table, levelLabel, prefixSheet);
      appendTableSheet(wb, usedNames, {
        sheetName: sheetBase,
        hierarchyCols: hCols,
        metricCols,
        rows,
        includeTotals
      });
    }
  } else if (result.type === "paginated") {
    let cols = expandTableColumns(result.table.columns, { includePercentages: false });
    let rows = result.rows || [];
    const hasSlsCol = rows.some((r) => Boolean(r.kode_sls || r.id_sls));
    if (allocation && hasSlsCol) {
      rows = rows.map((r) => attachOfficersToRow(r, allocation, "kode_sls"));
      cols = [...cols, ...extraOfficerCols];
    }
    const sheetBase = result.table.isRowDetail
      ? buildCompactSheetName({ title: result.table.parentTitle || result.table.title }, "Daftar Ruta", prefixSheet)
      : prefixSheet
      ? formatReadableTableTitle(result.table)
      : "Daftar Data";
    appendTableSheet(wb, usedNames, {
      sheetName: sheetBase,
      hierarchyCols: [],
      metricCols: cols,
      rows,
      includeTotals: false
    });
  }
}

function appendOfficerProgressSheets(
  wb,
  usedNames,
  results,
  allocation,
  { allowedSlsSet = null, includePercentages = true, includeTotals = true, fasihData = null } = {}
) {
  if (!allocation && !(fasihData?.records?.length > 0)) return;
  const datasets = buildOfficerProgressDatasets(results, allocation, { allowedSlsSet, fasihData });
  if (!datasets) return;

  const pclMetrics = expandTableColumns(datasets.pclMetricCols, { includePercentages });
  const pmlMetrics = expandTableColumns(datasets.pmlMetricCols, { includePercentages });

  appendTableSheet(wb, usedNames, {
    sheetName: "Progres PCL",
    hierarchyCols: datasets.pclIdentityCols,
    metricCols: pclMetrics,
    rows: datasets.pclRows,
    includeTotals
  });

  appendTableSheet(wb, usedNames, {
    sheetName: "Progres PML",
    hierarchyCols: datasets.pmlIdentityCols,
    metricCols: pmlMetrics,
    rows: datasets.pmlRows,
    includeTotals
  });
}

async function writeWorkbookUint8(wb) {
  const buffer = await wb.xlsx.writeBuffer();
  return new Uint8Array(buffer);
}

/**
 * Package crawl results into either a single .xlsx Uint8Array or a .zip Uint8Array.
 *
 * outputMode:
 * - "single_xlsx": 1 multi-sheet .xlsx
 * - "zip_by_table": .zip containing 1 .xlsx per table
 * - "zip_by_level": .zip containing 1 .xlsx per region level
 * - "zip_by_kab": .zip containing 1 multi-sheet .xlsx per Kab/Kota
 * - "zip_by_kec": .zip containing 1 multi-sheet .xlsx per Kecamatan
 */
export async function packageExportResults(
  results,
  {
    outputMode = "single_xlsx",
    includePercentages = true,
    includeTotals = true,
    includeInfoSheet = true,
    filterSummary = [],
    allocation = null,
    fasihData = null,
    baseFilename = "SPKRT 2027 - Ekspor"
  } = {}
) {
  const effectiveResults = results && results.length > 0 ? results : fasihData ? buildStandaloneFasihResults(fasihData) : [];
  const stamp = new Date().toISOString().slice(0, 16).replace(/[:T]/g, "-");
  const cleanBase = sanitizeFilename(baseFilename);
  const effectiveFilterSummary = allocation
    ? [
        ...filterSummary,
        [
          "Alokasi Petugas",
          `${allocation.fileName} (${allocation.totalSls} SLS, ${allocation.totalPml} PML, ${allocation.totalPcl} PCL)`
        ]
      ]
    : filterSummary;

  if (outputMode === "single_xlsx") {
    const wb = new ExcelJS.Workbook();
    wb.creator = "SPKRT 2027 Bulk Excel & Explorer";
    wb.created = new Date();
    const usedNames = new Set();
    const prefixDrill = effectiveResults.filter((r) => r.type === "drilldown").length > 1;
    const prefixPag = effectiveResults.filter((r) => r.type === "paginated").length > 1;
    for (const r of effectiveResults) {
      const prefixSheet = r.type === "drilldown" ? prefixDrill : prefixPag;
      appendResultToWorkbook(wb, usedNames, r, { prefixSheet, includePercentages, includeTotals, allocation, fasihData });
    }
    if (fasihData) {
      appendFasihDaftarSheet(wb, usedNames, fasihData, { allocation });
    }
    appendOfficerProgressSheets(wb, usedNames, effectiveResults, allocation, { includePercentages, includeTotals, fasihData });
    if (includeInfoSheet) {
      appendInfoSheet(wb, usedNames, buildInfoEntries(effectiveResults, effectiveFilterSummary, fasihData));
    }
    const bytes = await writeWorkbookUint8(wb);
    return {
      filename: `${cleanBase} - ${stamp}.xlsx`,
      mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      bytes
    };
  }

  const zip = new JSZip();

  if (outputMode === "zip_by_table") {
    const usedTableFiles = new Set();
    for (const r of effectiveResults) {
      const wb = new ExcelJS.Workbook();
      const usedNames = new Set();
      appendResultToWorkbook(wb, usedNames, r, { prefixSheet: false, includePercentages, includeTotals, allocation, fasihData });
      if (fasihData) {
        appendFasihDaftarSheet(wb, usedNames, fasihData, { allocation });
      }
      appendOfficerProgressSheets(wb, usedNames, [r], allocation, { includePercentages, includeTotals, fasihData });
      if (includeInfoSheet) {
        appendInfoSheet(wb, usedNames, buildInfoEntries([r], effectiveFilterSummary, fasihData));
      }
      const rawTitle = sanitizeFilename(formatReadableTableTitle(r.table)).slice(0, 60);
      let fname = `${rawTitle}.xlsx`;
      let idx = 2;
      while (usedTableFiles.has(fname.toLowerCase())) {
        fname = `${rawTitle} (${idx}).xlsx`;
        idx += 1;
      }
      usedTableFiles.add(fname.toLowerCase());
      zip.file(fname, await writeWorkbookUint8(wb));
    }
  } else if (outputMode === "zip_by_level") {
    const levelsMap = new Map();
    const paginatedList = [];
    for (const r of effectiveResults) {
      if (r.type === "drilldown") {
        for (const lvl of r.levels) {
          const list = levelsMap.get(lvl) || [];
          list.push({ table: r.table, rows: r.rowsByLevel[lvl] || [] });
          levelsMap.set(lvl, list);
        }
      } else {
        paginatedList.push(r);
      }
    }

    const extraOfficerCols = allocation ? getOfficerExtraColumns(allocation) : [];
    const fasihMetricCols = fasihData?.byLevel ? expandTableColumns(FASIH_METRIC_COLUMNS, { includePercentages }) : [];
    for (const [lvl, items] of levelsMap.entries()) {
      const wb = new ExcelJS.Workbook();
      const usedNames = new Set();
      const hCols = getHierarchyColumnsForLevel(lvl);
      const levelSheetLabel = LEVEL_SHEET_NAMES[lvl] || LEVEL_LABELS[lvl] || lvl;
      for (const item of items) {
        const baseCols = expandTableColumns(item.table.columns, { includePercentages });
        let metricCols = item.table.isFasihStandalone || !fasihData?.byLevel ? baseCols : [...baseCols, ...fasihMetricCols];
        let rows = fasihData?.byLevel ? item.rows.map((r) => attachFasihCountsToRow(r, fasihData.byLevel[lvl])) : item.rows;
        if (lvl === "sls" && allocation) {
          rows = rows.map((r) => attachOfficersToRow(r, allocation, "id_wilayah"));
          metricCols = [...extraOfficerCols, ...metricCols];
        }
        appendTableSheet(wb, usedNames, {
          sheetName: buildCompactSheetName(item.table, levelSheetLabel, items.length > 1),
          hierarchyCols: hCols,
          metricCols,
          rows,
          includeTotals
        });
      }
      if (includeInfoSheet) {
        appendInfoSheet(wb, usedNames, buildInfoEntries(effectiveResults, effectiveFilterSummary, fasihData));
      }
      zip.file(`${levelSheetLabel}.xlsx`, await writeWorkbookUint8(wb));
    }

    if (paginatedList.length > 0) {
      const wb = new ExcelJS.Workbook();
      const usedNames = new Set();
      for (const r of paginatedList) {
        appendResultToWorkbook(wb, usedNames, r, {
          prefixSheet: paginatedList.length > 1,
          includePercentages,
          includeTotals,
          allocation
        });
      }
      if (includeInfoSheet) {
        appendInfoSheet(wb, usedNames, buildInfoEntries(paginatedList, effectiveFilterSummary, fasihData));
      }
      zip.file("Daftar Rincian.xlsx", await writeWorkbookUint8(wb));
    }

    if (fasihData?.records?.length > 0) {
      const wbFasih = new ExcelJS.Workbook();
      const usedFasih = new Set();
      appendFasihDaftarSheet(wbFasih, usedFasih, fasihData, { allocation });
      if (includeInfoSheet) {
        appendInfoSheet(wbFasih, usedFasih, buildInfoEntries(effectiveResults, effectiveFilterSummary, fasihData));
      }
      zip.file("Daftar FASIH.xlsx", await writeWorkbookUint8(wbFasih));
    }

    if (allocation || fasihData?.records?.length > 0) {
      const wbProg = new ExcelJS.Workbook();
      const usedProg = new Set();
      appendOfficerProgressSheets(wbProg, usedProg, effectiveResults, allocation, { includePercentages, includeTotals, fasihData });
      if (wbProg.worksheets.length > 0) {
        zip.file("Progres Petugas.xlsx", await writeWorkbookUint8(wbProg));
      }
    }
  } else if (outputMode === "zip_by_kab" || outputMode === "zip_by_kec") {
    const codeField = outputMode === "zip_by_kab" ? "kode_kab" : "kode_kec";
    const nameField = outputMode === "zip_by_kab" ? "nama_kab" : "nama_kec";
    const groupGroups = new Map();

    const ensureGroup = (code, name) => {
      const key = String(code || "TANPA_KODE");
      if (!groupGroups.has(key)) {
        groupGroups.set(key, { code: key, name: name || key, items: new Map(), fasihRecords: [] });
      }
      return groupGroups.get(key);
    };

    for (let rIdx = 0; rIdx < effectiveResults.length; rIdx += 1) {
      const r = effectiveResults[rIdx];
      if (r.type === "drilldown") {
        for (const lvl of r.levels) {
          for (const row of r.rowsByLevel[lvl] || []) {
            if (!row[codeField]) continue;
            const grp = ensureGroup(row[codeField], row[nameField]);
            if (!grp.items.has(rIdx)) {
              grp.items.set(rIdx, { type: "drilldown", table: r.table, levels: [...r.levels], rowsByLevel: {} });
            }
            const clone = grp.items.get(rIdx);
            if (!clone.rowsByLevel[lvl]) clone.rowsByLevel[lvl] = [];
            clone.rowsByLevel[lvl].push(row);
          }
        }
      } else if (r.type === "paginated") {
        for (const row of r.rows || []) {
          const code = row[codeField];
          if (!code) continue;
          const grp = ensureGroup(code, row[nameField]);
          if (!grp.items.has(rIdx)) {
            grp.items.set(rIdx, { type: "paginated", table: r.table, rows: [] });
          }
          grp.items.get(rIdx).rows.push(row);
        }
      }
    }

    for (const fRec of fasihData?.records || []) {
      const code = fRec[codeField];
      if (!code) continue;
      const grp = ensureGroup(code, fRec[nameField]);
      grp.fasihRecords.push(fRec);
    }

    if (groupGroups.size === 0) {
      throw new Error(
        `Tidak ada data dengan kolom ${codeField} untuk dipisah. Pastikan level ${
          outputMode === "zip_by_kab" ? "Kab/Kota" : "Kecamatan"
        } atau di bawahnya ikut dicentang.`
      );
    }

    for (const grp of groupGroups.values()) {
      const wb = new ExcelJS.Workbook();
      const usedNames = new Set();
      const grpResults = [...grp.items.values()];
      const prefixDrill = grpResults.filter((r) => r.type === "drilldown").length > 1;
      const prefixPag = grpResults.filter((r) => r.type === "paginated").length > 1;
      for (const item of grpResults) {
        if (item.type === "drilldown") {
          item.levels = item.levels.filter((lvl) => (item.rowsByLevel[lvl] || []).length > 0);
        }
        const prefixSheet = item.type === "drilldown" ? prefixDrill : prefixPag;
        appendResultToWorkbook(wb, usedNames, item, { prefixSheet, includePercentages, includeTotals, allocation, fasihData });
      }
      if (grp.fasihRecords.length > 0) {
        appendFasihDaftarSheet(wb, usedNames, fasihData, { records: grp.fasihRecords, allocation });
      }
      const grpFasihData = grp.fasihRecords.length > 0 ? { ...fasihData, records: grp.fasihRecords } : null;
      if (allocation || grpFasihData) {
        const allowedSlsSet = allocation
          ? new Set(
              Object.values(allocation.bySls)
                .filter((a) => a.id_sls.startsWith(grp.code) || a[codeField] === grp.code)
                .map((a) => a.id_sls)
            )
          : new Set(grp.fasihRecords.map((r) => r.kode_sls).filter(Boolean));
        if (allowedSlsSet.size > 0) {
          appendOfficerProgressSheets(wb, usedNames, grpResults, allocation, {
            allowedSlsSet,
            includePercentages,
            includeTotals,
            fasihData: grpFasihData
          });
        }
      }
      if (includeInfoSheet) {
        appendInfoSheet(
          wb,
          usedNames,
          buildInfoEntries(grpResults, [...effectiveFilterSummary, ["Wilayah File", `${grp.code} - ${grp.name}`]], fasihData)
        );
      }
      const fname = `${sanitizeFilename(grp.code)} - ${sanitizeFilename(grp.name)}.xlsx`;
      zip.file(fname, await writeWorkbookUint8(wb));
    }
  } else {
    throw new Error(`Mode output tidak dikenal: ${outputMode}`);
  }

  const zipBytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  return {
    filename: `${cleanBase} - ${stamp}.zip`,
    mimeType: "application/zip",
    bytes: zipBytes
  };
}
