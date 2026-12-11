import ExcelJS from "exceljs";
import { FASIH_METRIC_COLUMNS } from "./fasih-crawler.js";
import { formatReadableTableTitle } from "./schema-discoverer.js";

const HEADER_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFA67C00" } };
const HEADER_FONT = { name: "Calibri", size: 11, bold: true, color: { argb: "FFFFFFFF" } };
const BODY_FONT = { name: "Calibri", size: 10.5, color: { argb: "FF1F2937" } };
const THIN_BORDER = {
  top: { style: "thin", color: { argb: "FFD1D5DB" } },
  left: { style: "thin", color: { argb: "FFD1D5DB" } },
  bottom: { style: "thin", color: { argb: "FFD1D5DB" } },
  right: { style: "thin", color: { argb: "FFD1D5DB" } }
};

export const TEMPLATE_COLUMNS = [
  { key: "id_sls", label: "id_sls", width: 20, isCode: true },
  { key: "kode_kec", label: "kode_kec", width: 12, isCode: true },
  { key: "nama_kec", label: "nama_kec", width: 22 },
  { key: "kode_desa", label: "kode_desa", width: 14, isCode: true },
  { key: "nama_desa", label: "nama_desa", width: 24 },
  { key: "nama_sls", label: "nama_sls", width: 16 },
  { key: "nks", label: "nks", width: 12, isCode: true },
  { key: "pml", label: "pml", width: 26 },
  { key: "pcl", label: "pcl", width: 26 },
  { key: "kontak_pml", label: "kontak_pml", width: 18, isCode: true },
  { key: "kontak_pcl", label: "kontak_pcl", width: 18, isCode: true },
  { key: "email_pml", label: "email_pml", width: 28 },
  { key: "email_pcl", label: "email_pcl", width: 28 },
  { key: "keterangan", label: "keterangan", width: 22 }
];

const HEADER_ALIASES = {
  id_sls: ["id_sls", "idsls", "kode_sls", "kodesls", "sls_id", "kode_sub_sls_gabung"],
  kode_kec: ["kode_kec", "kkec", "kode_kecamatan"],
  nama_kec: ["nama_kec", "kec", "kecamatan", "nama_kecamatan"],
  kode_desa: ["kode_desa", "kkel", "kode_kel", "kode_desa_kel", "kode_kelurahan"],
  nama_desa: ["nama_desa", "kel", "desa", "nama_kel", "desa_kelurahan", "desa_kelurahan_nagari"],
  nama_sls: ["nama_sls", "rt", "sls", "nama_rt"],
  nks: ["nks"],
  pml: ["pml", "nama_pml", "pengawas"],
  pcl: ["pcl", "ppl", "nama_pcl", "nama_ppl", "pencacah"],
  kontak_pml: ["kontak_pml", "hp_pml", "no_hp_pml", "telp_pml", "no_telp_pml", "wa_pml"],
  kontak_pcl: ["kontak_pcl", "hp_pcl", "no_hp_pcl", "telp_pcl", "no_telp_pcl", "wa_pcl", "kontak_ppl", "hp_ppl"],
  email_pml: ["email_pml", "surel_pml"],
  email_pcl: ["email_pcl", "email_ppl", "surel_pcl"],
  keterangan: ["keterangan", "ket", "catatan"]
};

export function normalizeHeaderName(raw) {
  return String(raw ?? "")
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
}

export function extractCellText(val) {
  if (val === null || val === undefined) return "";
  if (typeof val === "object") {
    if (val.result !== undefined) return extractCellText(val.result);
    if (Array.isArray(val.richText)) return val.richText.map((r) => r.text || "").join("").trim();
    if (val.text !== undefined) return String(val.text).trim();
    if (val instanceof Date) return val.toISOString();
    return "";
  }
  return String(val).trim();
}

export function normalizeSlsCode(raw) {
  const cleaned = extractCellText(raw).replace(/\s+/g, "");
  return cleaned;
}

/**
 * Generate a clean downloadable Excel template workbook (.xlsx) for officer allocation.
 */
export async function buildAllocationTemplateBytes() {
  const wb = new ExcelJS.Workbook();
  wb.creator = "SPKRT 2027 Bulk Excel & Explorer";
  wb.created = new Date();

  const ws = wb.addWorksheet("Alokasi_Petugas");
  ws.columns = TEMPLATE_COLUMNS.map((c) => ({ header: c.label, key: c.key, width: c.width }));

  const hRow = ws.getRow(1);
  hRow.height = 24;
  hRow.eachCell((cell) => {
    cell.font = HEADER_FONT;
    cell.fill = HEADER_FILL;
    cell.border = THIN_BORDER;
    cell.alignment = { vertical: "middle", horizontal: "center" };
  });

  const sampleRows = [
    {
      id_sls: "9901010001000101",
      kode_kec: "9901010",
      nama_kec: "KECAMATAN CONTOH",
      kode_desa: "9901010001",
      nama_desa: "DESA CONTOH",
      nama_sls: "RT 001",
      nks: "150001",
      pml: "Petugas PML 1",
      pcl: "Petugas PCL 1",
      kontak_pml: "081200000001",
      kontak_pcl: "081200000002",
      email_pml: "pml1@contoh.id",
      email_pcl: "pcl1@contoh.id",
      keterangan: "CONTOH - ganti dengan data SLS wilayah Anda"
    },
    {
      id_sls: "9901010001000201",
      kode_kec: "9901010",
      nama_kec: "KECAMATAN CONTOH",
      kode_desa: "9901010001",
      nama_desa: "DESA CONTOH",
      nama_sls: "RT 002",
      nks: "150002",
      pml: "Petugas PML 1",
      pcl: "Petugas PCL 2",
      kontak_pml: "081200000001",
      kontak_pcl: "081200000003",
      email_pml: "pml1@contoh.id",
      email_pcl: "pcl2@contoh.id",
      keterangan: "CONTOH - ganti dengan data SLS wilayah Anda"
    }
  ];

  sampleRows.forEach((rowObj, idx) => {
    const r = ws.getRow(idx + 2);
    r.height = 20;
    TEMPLATE_COLUMNS.forEach((col, cIdx) => {
      const cell = r.getCell(cIdx + 1);
      cell.value = String(rowObj[col.key] ?? "");
      cell.font = BODY_FONT;
      cell.border = THIN_BORDER;
      if (col.isCode) cell.numFmt = "@";
    });
  });

  ws.views = [{ state: "frozen", ySplit: 1 }];
  ws.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: TEMPLATE_COLUMNS.length }
  };

  // Enforce text format on code columns across rows 2..500 so Excel preserves leading zeros
  TEMPLATE_COLUMNS.forEach((col, cIdx) => {
    if (col.isCode) {
      ws.getColumn(cIdx + 1).numFmt = "@";
    }
  });

  const buf = await wb.xlsx.writeBuffer();
  return new Uint8Array(buf);
}

/**
 * Create a structured allocation object from normalized rows.
 */
export function buildAllocationStoreObject(rows, fileName = "alokasi.xlsx") {
  const bySls = {};
  const pmlSet = new Set();
  const pclSet = new Set();
  let hasKontak = false;
  let hasEmail = false;
  let hasKeterangan = false;
  let duplicates = 0;

  for (const r of rows) {
    const idSls = normalizeSlsCode(r.id_sls);
    if (!idSls || idSls.length < 10) continue;
    const pml = extractCellText(r.pml);
    const pcl = extractCellText(r.pcl);
    if (!pml && !pcl) continue;

    if (bySls[idSls]) duplicates += 1;

    const entry = {
      id_sls: idSls,
      kode_kec: extractCellText(r.kode_kec) || idSls.slice(0, 7),
      nama_kec: extractCellText(r.nama_kec),
      kode_desa: extractCellText(r.kode_desa) || idSls.slice(0, 10),
      nama_desa: extractCellText(r.nama_desa),
      nama_sls: extractCellText(r.nama_sls),
      nks: extractCellText(r.nks),
      pml: pml || "-",
      pcl: pcl || "-",
      kontak_pml: extractCellText(r.kontak_pml),
      kontak_pcl: extractCellText(r.kontak_pcl),
      email_pml: extractCellText(r.email_pml),
      email_pcl: extractCellText(r.email_pcl),
      keterangan: extractCellText(r.keterangan)
    };

    if (entry.kontak_pml || entry.kontak_pcl) hasKontak = true;
    if (entry.email_pml || entry.email_pcl) hasEmail = true;
    if (entry.keterangan) hasKeterangan = true;
    if (entry.pml && entry.pml !== "-") pmlSet.add(entry.pml);
    if (entry.pcl && entry.pcl !== "-") pclSet.add(entry.pcl);

    bySls[idSls] = entry;
  }

  const totalSls = Object.keys(bySls).length;
  if (totalSls === 0) {
    throw new Error("Tidak ada baris valid dengan id_sls dan nama PML/PCL pada file Excel.");
  }

  return {
    fileName,
    uploadedAt: new Date().toISOString(),
    totalSls,
    totalPml: pmlSet.size,
    totalPcl: pclSet.size,
    duplicates,
    hasKontak,
    hasEmail,
    hasKeterangan,
    pmlList: [...pmlSet].sort((a, b) => a.localeCompare(b, "id")),
    pclList: [...pclSet].sort((a, b) => a.localeCompare(b, "id")),
    bySls
  };
}

/**
 * Parse an uploaded Excel file into the extension's officer allocation store structure.
 */
export async function parseAllocationWorkbook(bufferOrUint8, fileName = "alokasi.xlsx") {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bufferOrUint8);

  const ws =
    wb.worksheets.find((s) => /alokasi_petugas/i.test(s.name)) ||
    wb.worksheets.find((s) => /alokasi/i.test(s.name)) ||
    wb.worksheets[0];

  if (!ws) {
    throw new Error("File Excel tidak memiliki worksheet.");
  }

  let headerRowNum = -1;
  let colMap = {};

  const maxScanRow = Math.min(ws.rowCount, 12);
  for (let r = 1; r <= maxScanRow; r += 1) {
    const row = ws.getRow(r);
    const candidateMap = {};
    const maxCol = Math.min(ws.columnCount || 40, 50);

    for (let c = 1; c <= maxCol; c += 1) {
      const hNorm = normalizeHeaderName(extractCellText(row.getCell(c).value));
      if (!hNorm) continue;

      for (const [stdKey, aliases] of Object.entries(HEADER_ALIASES)) {
        if (!candidateMap[stdKey] && aliases.includes(hNorm)) {
          candidateMap[stdKey] = c;
        }
      }
    }

    if (candidateMap.id_sls && (candidateMap.pml || candidateMap.pcl)) {
      headerRowNum = r;
      colMap = candidateMap;
      break;
    }
  }

  if (headerRowNum === -1) {
    throw new Error("Header kolom wajib (id_sls, pml, pcl) tidak ditemukan pada 12 baris pertama.");
  }

  // Handle multi-row template where row+1 is technical short-name (e.g. "idsls", "pml", "pcl")
  let dataStartRow = headerRowNum + 1;
  if (dataStartRow <= ws.rowCount) {
    const probeSls = normalizeSlsCode(ws.getRow(dataStartRow).getCell(colMap.id_sls).value);
    if (probeSls && !/^\d{10,16}$/.test(probeSls)) {
      dataStartRow += 1;
    }
  }

  const parsedRows = [];
  for (let r = dataStartRow; r <= ws.rowCount; r += 1) {
    const row = ws.getRow(r);
    const obj = {};
    for (const [stdKey, cIdx] of Object.entries(colMap)) {
      obj[stdKey] = row.getCell(cIdx).value;
    }
    if (normalizeSlsCode(obj.id_sls)) {
      parsedRows.push(obj);
    }
  }

  return buildAllocationStoreObject(parsedRows, fileName);
}

/**
 * Lookup officer allocation for a row by 16-digit SLS code.
 */
export function getOfficerForSls(allocation, slsCode) {
  if (!allocation?.bySls || !slsCode) return null;
  return allocation.bySls[String(slsCode).trim()] || null;
}

/**
 * Enrich drilldown SLS rows or paginated rows (with kode_sls) with PML/PCL columns.
 */
export function attachOfficersToRow(row, allocation, slsField = "id_wilayah") {
  if (!allocation?.bySls) return row;
  const code = row[slsField] || row.kode_sls || row.id_sls;
  const info = getOfficerForSls(allocation, code);
  if (!info) return row;
  return {
    ...row,
    pml: info.pml,
    pcl: info.pcl,
    kontak_pml: info.kontak_pml || "",
    kontak_pcl: info.kontak_pcl || "",
    keterangan_alokasi: info.keterangan || ""
  };
}

export function getOfficerExtraColumns(allocation, { includeEmail = false } = {}) {
  if (!allocation) return [];
  const cols = [
    { key: "pml", label: "PML", type: "string" },
    { key: "pcl", label: "PCL", type: "string" }
  ];
  if (allocation.hasKontak) {
    cols.push({ key: "kontak_pml", label: "Kontak PML", type: "string", isCode: true });
    cols.push({ key: "kontak_pcl", label: "Kontak PCL", type: "string", isCode: true });
  }
  if (includeEmail && allocation.hasEmail) {
    cols.push({ key: "email_pml", label: "Email PML", type: "string" });
    cols.push({ key: "email_pcl", label: "Email PCL", type: "string" });
  }
  if (allocation.hasKeterangan) {
    cols.push({ key: "keterangan_alokasi", label: "Keterangan Alokasi", type: "string" });
  }
  return cols;
}

function classifyRowProgress(row) {
  const prog = String(
    row.progres ?? row.status_pendataan ?? row.status_dok ?? row.status_entri ?? row.status ?? row.status_dokumen ?? ""
  )
    .trim()
    .toLowerCase();
  if (/selesai|clean|sudah|complete/.test(prog)) return "selesai";
  if (/proses|berlangsung|draft|progress/.test(prog)) return "proses";
  return "belum";
}

function classifyIdentResult(row) {
  const res = String(row.hasil_identifikasi_rinci ?? row.hasil_identifikasi ?? "").trim().toLowerCase();
  if (!res) return null;
  if (res === "eligible") return "eligible";
  return "tidak_eligible";
}

/**
 * Build Progress_PCL and Progress_PML datasets from crawled results + allocation map (+ optional FASIH data).
 * Optionally restrict entries to allowedSlsSet (used when splitting ZIP per Kab/Kec).
 */
export function buildOfficerProgressDatasets(results, allocation, { allowedSlsSet = null, fasihData = null } = {}) {
  const fasihRecordsAll = Array.isArray(fasihData?.records) ? fasihData.records : [];
  const fasihRecords = allowedSlsSet
    ? fasihRecordsAll.filter((r) => allowedSlsSet.has(String(r.kode_sls || "")))
    : fasihRecordsAll;
  const hasFasih = fasihRecords.length > 0;

  if (!allocation?.bySls && !hasFasih) return null;

  const allocEntries = allocation?.bySls
    ? Object.values(allocation.bySls).filter((a) => !allowedSlsSet || allowedSlsSet.has(a.id_sls))
    : [];
  if (allocEntries.length === 0 && !hasFasih) return null;

  // Find SLS-level drilldown metrics and paginated row-level status metrics
  const drilldownTables = [];
  const paginatedResults = [];

  for (const r of results || []) {
    if (r.type === "drilldown" && r.levels?.includes("sls")) {
      drilldownTables.push(r);
    } else if (r.type === "paginated" && (r.rows || []).some((row) => Boolean(row.kode_sls || row.id_sls))) {
      paginatedResults.push(r);
    }
  }

  // Primary drilldown metric columns (use first SLS-level drilldown table to keep monitoring columns clean)
  const primaryDrill = drilldownTables[0] || null;
  const drillNumCols = primaryDrill
    ? (primaryDrill.table.columns || []).filter((c) => c.type === "number" || c.type === "currency" || !c.type)
    : [];
  const hasPaginatedStatus = paginatedResults.length > 0;
  const hasIdentResult = paginatedResults.some((p) => (p.rows || []).some((r) => Boolean(r.hasil_identifikasi || r.hasil_identifikasi_rinci)));

  // Build PCL map keyed by `${pml}|||${pcl}`
  const pclMap = new Map();
  const getPclBucket = (entry) => {
    const pmlName = entry.pml || "-";
    const pclName = entry.pcl || "-";
    const key = `${pmlName}|||${pclName}`;
    if (!pclMap.has(key)) {
      const base = {
        pml: pmlName,
        pcl: pclName,
        kontak_pcl: entry.kontak_pcl || "",
        kontak_pml: entry.kontak_pml || "",
        email_pcl: entry.email_pcl || "",
        sls_alokasi: 0,
        sls_terpantau: 0,
        _slsAllocSet: new Set(),
        _slsSeen: new Set(),
        total_baris: 0,
        baris_selesai: 0,
        baris_proses: 0,
        baris_belum: 0,
        baris_eligible: 0,
        baris_tidak_eligible: 0,
        fasih_total: 0,
        fasih_open: 0,
        fasih_draft: 0,
        fasih_submit: 0,
        fasih_reject: 0,
        fasih_completed: 0
      };
      for (const c of drillNumCols) base[c.key] = 0;
      pclMap.set(key, base);
    }
    return pclMap.get(key);
  };

  for (const entry of allocEntries) {
    const b = getPclBucket(entry);
    b.sls_alokasi += 1;
    b._slsAllocSet.add(entry.id_sls);
  }

  // Fallback officer lookup when allocation Excel is not uploaded but FASIH data is available
  const syntheticBySls = new Map();
  if (!allocation?.bySls && hasFasih) {
    for (const rec of fasihRecords) {
      const entry = {
        id_sls: rec.kode_sls,
        pml: rec.pml || "-",
        pcl: rec.pcl || "-",
        kontak_pcl: "",
        kontak_pml: "",
        email_pcl: rec.pcl_email || ""
      };
      if (rec.kode_sls && !syntheticBySls.has(rec.kode_sls)) {
        syntheticBySls.set(rec.kode_sls, entry);
      }
      const b = getPclBucket(entry);
      if (rec.kode_sls && !b._slsAllocSet.has(rec.kode_sls)) {
        b._slsAllocSet.add(rec.kode_sls);
        b.sls_alokasi += 1;
      }
    }
  }

  const lookupOfficer = (slsCode) => {
    if (!slsCode) return null;
    const code = String(slsCode).trim();
    return allocation?.bySls ? getOfficerForSls(allocation, code) : syntheticBySls.get(code) || null;
  };

  if (primaryDrill) {
    for (const row of primaryDrill.rowsByLevel.sls || []) {
      const info = lookupOfficer(row.id_wilayah);
      if (!info) continue;
      if (allowedSlsSet && !allowedSlsSet.has(info.id_sls)) continue;
      const b = getPclBucket(info);
      let hasAnyVal = false;
      for (const c of drillNumCols) {
        const num = Number(row[c.key]);
        if (!Number.isNaN(num) && row[c.key] !== null && row[c.key] !== undefined) {
          b[c.key] += num;
          if (num > 0) hasAnyVal = true;
        }
      }
      if (hasAnyVal && !b._slsSeen.has(info.id_sls)) {
        b._slsSeen.add(info.id_sls);
        b.sls_terpantau += 1;
      }
    }
  }

  for (const pRes of paginatedResults) {
    for (const row of pRes.rows || []) {
      const code = row.kode_sls || row.id_sls;
      const info = lookupOfficer(code);
      if (!info) continue;
      if (allowedSlsSet && !allowedSlsSet.has(info.id_sls)) continue;
      const b = getPclBucket(info);
      b.total_baris += 1;
      const status = classifyRowProgress(row);
      if (status === "selesai") b.baris_selesai += 1;
      else if (status === "proses") b.baris_proses += 1;
      else b.baris_belum += 1;

      const ident = classifyIdentResult(row);
      if (ident === "eligible") b.baris_eligible += 1;
      else if (ident === "tidak_eligible") b.baris_tidak_eligible += 1;

      if (!primaryDrill && !b._slsSeen.has(info.id_sls)) {
        b._slsSeen.add(info.id_sls);
        b.sls_terpantau += 1;
      }
    }
  }

  for (const rec of fasihRecords) {
    const info = allocation?.bySls
      ? getOfficerForSls(allocation, rec.kode_sls)
      : { pml: rec.pml || "-", pcl: rec.pcl || "-", email_pcl: rec.pcl_email || "" };
    if (!info) continue;
    const b = getPclBucket(info);
    b.fasih_total += 1;
    const bucketKey = `fasih_${rec.status_bucket || "other"}`;
    if (b[bucketKey] !== undefined) {
      b[bucketKey] += 1;
    }
    if (!primaryDrill && rec.kode_sls && !b._slsSeen.has(rec.kode_sls)) {
      b._slsSeen.add(rec.kode_sls);
      b.sls_terpantau += 1;
    }
  }

  // Finalize percentages and strip internal sets
  const pclRows = [...pclMap.values()].map((b) => {
    const out = { ...b };
    delete out._slsSeen;
    delete out._slsAllocSet;
    out.sls_terpantau__pct = out.sls_alokasi > 0 ? Number(((out.sls_terpantau / out.sls_alokasi) * 100).toFixed(2)) : 0;
    for (const c of drillNumCols) {
      if (c.pctBaseKey) {
        const den = out[c.pctBaseKey];
        out[`${c.key}__pct`] = den > 0 ? Number(((out[c.key] / den) * 100).toFixed(2)) : 0;
      }
    }
    out.baris_selesai__pct = out.total_baris > 0 ? Number(((out.baris_selesai / out.total_baris) * 100).toFixed(2)) : 0;
    out.baris_eligible__pct = out.total_baris > 0 ? Number(((out.baris_eligible / out.total_baris) * 100).toFixed(2)) : 0;
    if (hasFasih) {
      for (const key of ["fasih_open", "fasih_draft", "fasih_submit", "fasih_reject", "fasih_completed"]) {
        out[`${key}__pct`] = out.fasih_total > 0 ? Number(((out[key] / out.fasih_total) * 100).toFixed(2)) : 0;
      }
    }
    return out;
  });

  pclRows.sort((a, b) => a.pml.localeCompare(b.pml, "id") || a.pcl.localeCompare(b.pcl, "id"));

  // Aggregate Progress_PML from pclRows
  const pmlMap = new Map();
  for (const r of pclRows) {
    if (!pmlMap.has(r.pml)) {
      const base = {
        pml: r.pml,
        kontak_pml: r.kontak_pml || "",
        _pclSet: new Set(),
        jml_pcl: 0,
        sls_alokasi: 0,
        sls_terpantau: 0,
        total_baris: 0,
        baris_selesai: 0,
        baris_proses: 0,
        baris_belum: 0,
        baris_eligible: 0,
        baris_tidak_eligible: 0,
        fasih_total: 0,
        fasih_open: 0,
        fasih_draft: 0,
        fasih_submit: 0,
        fasih_reject: 0,
        fasih_completed: 0
      };
      for (const c of drillNumCols) base[c.key] = 0;
      pmlMap.set(r.pml, base);
    }
    const pb = pmlMap.get(r.pml);
    if (r.pcl && r.pcl !== "-") pb._pclSet.add(r.pcl);
    pb.sls_alokasi += r.sls_alokasi;
    pb.sls_terpantau += r.sls_terpantau;
    pb.total_baris += r.total_baris;
    pb.baris_selesai += r.baris_selesai;
    pb.baris_proses += r.baris_proses;
    pb.baris_belum += r.baris_belum;
    pb.baris_eligible += r.baris_eligible;
    pb.baris_tidak_eligible += r.baris_tidak_eligible;
    pb.fasih_total += r.fasih_total;
    pb.fasih_open += r.fasih_open;
    pb.fasih_draft += r.fasih_draft;
    pb.fasih_submit += r.fasih_submit;
    pb.fasih_reject += r.fasih_reject;
    pb.fasih_completed += r.fasih_completed;
    for (const c of drillNumCols) pb[c.key] += Number(r[c.key] || 0);
  }

  const pmlRows = [...pmlMap.values()].map((pb) => {
    const out = { ...pb, jml_pcl: pb._pclSet.size };
    delete out._pclSet;
    out.sls_terpantau__pct = out.sls_alokasi > 0 ? Number(((out.sls_terpantau / out.sls_alokasi) * 100).toFixed(2)) : 0;
    for (const c of drillNumCols) {
      if (c.pctBaseKey) {
        const den = out[c.pctBaseKey];
        out[`${c.key}__pct`] = den > 0 ? Number(((out[c.key] / den) * 100).toFixed(2)) : 0;
      }
    }
    out.baris_selesai__pct = out.total_baris > 0 ? Number(((out.baris_selesai / out.total_baris) * 100).toFixed(2)) : 0;
    out.baris_eligible__pct = out.total_baris > 0 ? Number(((out.baris_eligible / out.total_baris) * 100).toFixed(2)) : 0;
    if (hasFasih) {
      for (const key of ["fasih_open", "fasih_draft", "fasih_submit", "fasih_reject", "fasih_completed"]) {
        out[`${key}__pct`] = out.fasih_total > 0 ? Number(((out[key] / out.fasih_total) * 100).toFixed(2)) : 0;
      }
    }
    return out;
  });
  pmlRows.sort((a, b) => a.pml.localeCompare(b.pml, "id"));

  // Build column schemas for appendTableSheet
  const buildMetricCols = ({ includeJmlPcl = false } = {}) => {
    const cols = [];
    if (includeJmlPcl) {
      cols.push({ key: "jml_pcl", label: "Jumlah PCL", type: "number", group: "Alokasi SLS" });
    }
    cols.push(
      { key: "sls_alokasi", label: "SLS Alokasi", type: "number", group: "Alokasi SLS" },
      {
        key: "sls_terpantau",
        label: "SLS Terpantau",
        type: "number",
        group: "Alokasi SLS",
        pctBaseKey: "sls_alokasi"
      }
    );
    for (const c of drillNumCols) {
      cols.push({ ...c, group: c.group || formatReadableTableTitle(primaryDrill.table) });
    }
    if (hasFasih) {
      for (const fc of FASIH_METRIC_COLUMNS) {
        cols.push({ ...fc });
      }
    }
    if (hasPaginatedStatus) {
      cols.push(
        { key: "total_baris", label: "Total Baris", type: "number", group: "Progres Dokumen" },
        {
          key: "baris_selesai",
          label: "Selesai",
          type: "number",
          group: "Progres Dokumen",
          pctBaseKey: "total_baris"
        },
        {
          key: "baris_proses",
          label: "Sedang Proses",
          type: "number",
          group: "Progres Dokumen",
          pctBaseKey: "total_baris"
        },
        {
          key: "baris_belum",
          label: "Belum",
          type: "number",
          group: "Progres Dokumen",
          pctBaseKey: "total_baris"
        }
      );
      if (hasIdentResult) {
        cols.push(
          {
            key: "baris_eligible",
            label: "Eligible",
            type: "number",
            group: "Hasil Identifikasi",
            pctBaseKey: "total_baris"
          },
          {
            key: "baris_tidak_eligible",
            label: "Tidak Eligible",
            type: "number",
            group: "Hasil Identifikasi",
            pctBaseKey: "total_baris"
          }
        );
      }
    }
    return cols;
  };

  const pclMetricCols = buildMetricCols({ includeJmlPcl: false });
  const pmlMetricCols = buildMetricCols({ includeJmlPcl: true });

  const hasKontak = Boolean(allocation?.hasKontak);
  const pclIdentityCols = [{ key: "pcl", label: "PCL", type: "string" }];
  if (hasKontak) pclIdentityCols.push({ key: "kontak_pcl", label: "Kontak PCL", type: "string", isCode: true });
  pclIdentityCols.push({ key: "pml", label: "PML", type: "string" });

  const pmlIdentityCols = [{ key: "pml", label: "PML", type: "string" }];
  if (hasKontak) pmlIdentityCols.push({ key: "kontak_pml", label: "Kontak PML", type: "string", isCode: true });

  return {
    pclIdentityCols,
    pclRows,
    pclMetricCols,
    pmlIdentityCols,
    pmlRows,
    pmlMetricCols
  };
}
