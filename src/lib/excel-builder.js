import ExcelJS from "exceljs";
import JSZip from "jszip";
import { LEVEL_LABELS, LEVEL_SHEET_NAMES } from "./schema-discoverer.js";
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
  return String(name || "export")
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, "_")
    .replace(/\s+/g, "_")
    .replace(/_+/g, "_")
    .replace(/^_+|_+$/g, "")
    .slice(0, 120) || "export";
}

export function sanitizeSheetName(rawName, usedNames = new Set()) {
  let base = String(rawName || "Sheet")
    .replace(/[:\\/?*\[\]]/g, "_")
    .trim()
    .slice(0, 31) || "Sheet";

  let candidate = base;
  let counter = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const suffix = `_${counter}`;
    candidate = base.slice(0, 31 - suffix.length) + suffix;
    counter += 1;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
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
  const safeName = sanitizeSheetName("Info_Filter", usedSheetNames);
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

function buildInfoEntries(results, filterSummary) {
  const exportedAt = new Date().toLocaleString("id-ID", { dateStyle: "full", timeStyle: "medium" });
  const entries = [
    ["Sumber", "Dashboard SPKRT 2027 (dip.bps.go.id)"],
    ["Waktu Export", exportedAt]
  ];
  if (filterSummary && filterSummary.length > 0) {
    filterSummary.forEach(([label, val]) => entries.push([`Filter · ${label}`, val]));
  }
  results.forEach((item, idx) => {
    const prefix = results.length > 1 ? `Tabel #${idx + 1} · ` : "";
    entries.push([`${prefix}Judul Tabel`, item.table.title]);
    entries.push([`${prefix}Tab / Layout`, `${item.table.layoutName} (${item.table.layoutSlug})`]);
    entries.push([`${prefix}Datasource ID`, String(item.table.dataSourceId)]);
    if (item.latestDataPer) {
      entries.push([`${prefix}Update Data Server`, item.latestDataPer]);
    }
    if (item.table.footnote) {
      entries.push([`${prefix}Catatan`, item.table.footnote]);
    }
  });
  return entries;
}

function appendResultToWorkbook(
  wb,
  usedNames,
  result,
  { prefixSheet = false, includePercentages = true, includeTotals = true, allocation = null }
) {
  const tablePrefix = prefixSheet ? `${sanitizeFilename(result.table.tableKey).slice(0, 12)}_` : "";
  const extraOfficerCols = allocation ? getOfficerExtraColumns(allocation) : [];

  if (result.type === "drilldown") {
    const baseMetricCols = expandTableColumns(result.table.columns, { includePercentages });
    for (const lvl of result.levels) {
      const hCols = getHierarchyColumnsForLevel(lvl);
      let rows = result.rowsByLevel[lvl] || [];
      let metricCols = baseMetricCols;
      if (lvl === "sls" && allocation) {
        rows = rows.map((r) => attachOfficersToRow(r, allocation, "id_wilayah"));
        metricCols = [...extraOfficerCols, ...baseMetricCols];
      }
      const sheetBase = `${tablePrefix}${LEVEL_SHEET_NAMES[lvl] || LEVEL_LABELS[lvl] || lvl}`;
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
    const rawKey = String(result.table.tableKey || "Daftar_Data");
    const sheetBase = prefixSheet
      ? result.table.isRowDetail
        ? `${sanitizeFilename(result.table.parentTableKey || "Detail").slice(0, 12)}_Daftar_Ruta`
        : rawKey
      : rawKey;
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
  { allowedSlsSet = null, includePercentages = true, includeTotals = true } = {}
) {
  if (!allocation) return;
  const datasets = buildOfficerProgressDatasets(results, allocation, { allowedSlsSet });
  if (!datasets) return;

  const pclMetrics = expandTableColumns(datasets.pclMetricCols, { includePercentages });
  const pmlMetrics = expandTableColumns(datasets.pmlMetricCols, { includePercentages });

  appendTableSheet(wb, usedNames, {
    sheetName: "Progress_PCL",
    hierarchyCols: datasets.pclIdentityCols,
    metricCols: pclMetrics,
    rows: datasets.pclRows,
    includeTotals
  });

  appendTableSheet(wb, usedNames, {
    sheetName: "Progress_PML",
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
    baseFilename = "SPKRT2027_Export"
  } = {}
) {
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
    const prefixSheet = results.length > 1;
    for (const r of results) {
      appendResultToWorkbook(wb, usedNames, r, { prefixSheet, includePercentages, includeTotals, allocation });
    }
    appendOfficerProgressSheets(wb, usedNames, results, allocation, { includePercentages, includeTotals });
    if (includeInfoSheet) {
      appendInfoSheet(wb, usedNames, buildInfoEntries(results, effectiveFilterSummary));
    }
    const bytes = await writeWorkbookUint8(wb);
    return {
      filename: `${cleanBase}_${stamp}.xlsx`,
      mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      bytes
    };
  }

  const zip = new JSZip();

  if (outputMode === "zip_by_table") {
    for (const r of results) {
      const wb = new ExcelJS.Workbook();
      const usedNames = new Set();
      appendResultToWorkbook(wb, usedNames, r, { prefixSheet: false, includePercentages, includeTotals, allocation });
      appendOfficerProgressSheets(wb, usedNames, [r], allocation, { includePercentages, includeTotals });
      if (includeInfoSheet) {
        appendInfoSheet(wb, usedNames, buildInfoEntries([r], effectiveFilterSummary));
      }
      const fname = `${sanitizeFilename(r.table.tableKey)}_${sanitizeFilename(r.table.title).slice(0, 50)}.xlsx`;
      zip.file(fname, await writeWorkbookUint8(wb));
    }
  } else if (outputMode === "zip_by_level") {
    const levelsMap = new Map();
    const paginatedList = [];
    for (const r of results) {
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
    for (const [lvl, items] of levelsMap.entries()) {
      const wb = new ExcelJS.Workbook();
      const usedNames = new Set();
      const hCols = getHierarchyColumnsForLevel(lvl);
      for (const item of items) {
        let metricCols = expandTableColumns(item.table.columns, { includePercentages });
        let rows = item.rows;
        if (lvl === "sls" && allocation) {
          rows = rows.map((r) => attachOfficersToRow(r, allocation, "id_wilayah"));
          metricCols = [...extraOfficerCols, ...metricCols];
        }
        appendTableSheet(wb, usedNames, {
          sheetName: items.length > 1 ? `${item.table.tableKey}_${LEVEL_SHEET_NAMES[lvl]}` : LEVEL_SHEET_NAMES[lvl],
          hierarchyCols: hCols,
          metricCols,
          rows,
          includeTotals
        });
      }
      if (includeInfoSheet) {
        appendInfoSheet(wb, usedNames, buildInfoEntries(results, effectiveFilterSummary));
      }
      zip.file(`${LEVEL_SHEET_NAMES[lvl] || lvl}.xlsx`, await writeWorkbookUint8(wb));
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
        appendInfoSheet(wb, usedNames, buildInfoEntries(paginatedList, effectiveFilterSummary));
      }
      zip.file("Daftar_Rincian.xlsx", await writeWorkbookUint8(wb));
    }

    if (allocation) {
      const wbProg = new ExcelJS.Workbook();
      const usedProg = new Set();
      appendOfficerProgressSheets(wbProg, usedProg, results, allocation, { includePercentages, includeTotals });
      if (wbProg.worksheets.length > 0) {
        zip.file("Progress_Petugas.xlsx", await writeWorkbookUint8(wbProg));
      }
    }
  } else if (outputMode === "zip_by_kab" || outputMode === "zip_by_kec") {
    const codeField = outputMode === "zip_by_kab" ? "kode_kab" : "kode_kec";
    const nameField = outputMode === "zip_by_kab" ? "nama_kab" : "nama_kec";
    const groupGroups = new Map();

    const ensureGroup = (code, name) => {
      const key = String(code || "TANPA_KODE");
      if (!groupGroups.has(key)) {
        groupGroups.set(key, { code: key, name: name || key, items: new Map() });
      }
      return groupGroups.get(key);
    };

    for (let rIdx = 0; rIdx < results.length; rIdx += 1) {
      const r = results[rIdx];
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
      const prefixSheet = grpResults.length > 1;
      for (const item of grpResults) {
        if (item.type === "drilldown") {
          item.levels = item.levels.filter((lvl) => (item.rowsByLevel[lvl] || []).length > 0);
        }
        appendResultToWorkbook(wb, usedNames, item, { prefixSheet, includePercentages, includeTotals, allocation });
      }
      if (allocation) {
        const allowedSlsSet = new Set(
          Object.values(allocation.bySls)
            .filter((a) => a.id_sls.startsWith(grp.code) || a[codeField] === grp.code)
            .map((a) => a.id_sls)
        );
        if (allowedSlsSet.size > 0) {
          appendOfficerProgressSheets(wb, usedNames, grpResults, allocation, {
            allowedSlsSet,
            includePercentages,
            includeTotals
          });
        }
      }
      if (includeInfoSheet) {
        appendInfoSheet(
          wb,
          usedNames,
          buildInfoEntries(grpResults, [...effectiveFilterSummary, ["Wilayah File", `${grp.code} - ${grp.name}`]])
        );
      }
      const fname = `${sanitizeFilename(grp.code)}_${sanitizeFilename(grp.name)}.xlsx`;
      zip.file(fname, await writeWorkbookUint8(wb));
    }
  } else {
    throw new Error(`Mode output tidak dikenal: ${outputMode}`);
  }

  const zipBytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  return {
    filename: `${cleanBase}_${stamp}.zip`,
    mimeType: "application/zip",
    bytes: zipBytes
  };
}
