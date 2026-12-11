import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import JSZip from "jszip";

import { DipApiClient, QueueRunner } from "../src/lib/api-client.js";
import { FasihApiClient } from "../src/lib/fasih-client.js";
import {
  autoSelectSurveysAndPeriods,
  classifyFasihStatus,
  crawlFasihTargets,
  detectFasihMismatches,
  extractDipDomainContext,
  filterFasihRecords
} from "../src/lib/fasih-crawler.js";
import {
  SchemaDiscoverer,
  resolveInitialFilterValues,
  buildApiFilters,
  getSupportedLevels
} from "../src/lib/schema-discoverer.js";
import {
  crawlDrilldownTable,
  crawlPaginatedTable,
  filterExplorerRows
} from "../src/lib/crawler.js";
import { packageExportResults } from "../src/lib/excel-builder.js";
import {
  buildAllocationTemplateBytes,
  parseAllocationWorkbook
} from "../src/lib/officer-allocation.js";

const DUMMY_LAYOUTS = [
  { id: "1001", name: "Beranda", slug: "spkrt27-beranda-alur", navOrder: 1, isDefault: true },
  { id: "1002", name: "Tahap 1 · Pemutakhiran", slug: "spkrt27-pemutakhiran", navOrder: 2, isDefault: false },
  { id: "1003", name: "Tahap 2 · Pendataan", slug: "spkrt27-pendataan", navOrder: 3, isDefault: false }
];

const DUMMY_FILTERS = [
  { id: 201, layoutId: 1002, name: "Tahun", type: "select", targetField: "tahun", dependsOnFilterIds: [], defaultValue: 2027, sortOrder: 0, isActive: true },
  { id: 202, layoutId: 1002, name: "Triwulan", type: "multi_select", targetField: "triwulan", dependsOnFilterIds: [201], defaultValue: ["1"], sortOrder: 1, isActive: true },
  { id: 203, layoutId: 1002, name: "Provinsi", type: "multi_select", targetField: "kode_prov", dependsOnFilterIds: [], defaultValue: ["99"], sortOrder: 2, isActive: true },
  { id: 204, layoutId: 1002, name: "Kab/Kota", type: "multi_select", targetField: "kode_kab", dependsOnFilterIds: [203], defaultValue: ["9901"], sortOrder: 3, isActive: true }
];

const UPD1_SECTION = {
  type: "table",
  title: "Identifikasi_Upd-1 · Progres Pemutakhiran SLS",
  tableKey: "t_upd1",
  filterFields: ["tahun", "triwulan", "kode_prov", "kode_kab"],
  props: {
    dataSourceId: 1103,
    columns: [
      { key: "target_sls", label: "Target SLS", type: "number" },
      { key: "sls_selesai", label: "Selesai", type: "number", group: "Status SLS", pctBaseKey: "target_sls" }
    ],
    drilldown: { codeField: "kode_wilayah", startLevel: "provinsi", maxLevel: "desa" },
    queryConfig: { filters: [] }
  }
};

const UPD2_SECTION = {
  type: "table",
  title: "Identifikasi_Upd-2 · Hasil Identifikasi RT",
  tableKey: "t_upd2",
  filterFields: ["tahun", "triwulan", "kode_prov", "kode_kab"],
  props: {
    dataSourceId: 1104,
    columns: [
      { key: "jml_prelist", label: "Prelist", type: "number" },
      { key: "jml_hasil", label: "Hasil Identifikasi", type: "number" },
      { key: "eligible", label: "Eligible", type: "number", group: "Kelayakan", pctBaseKey: "jml_hasil" },
      { key: "tidak_eligible", label: "Tidak Eligible", type: "number", group: "Kelayakan", pctBaseKey: "jml_hasil" }
    ],
    drilldown: {
      codeField: "kode_wilayah",
      startLevel: "provinsi",
      maxLevel: "sls",
      dataLevel: { key: "sls", label: "SLS", nameField: "nama_wilayah" },
      rowDetail: {
        codeField: "kode_sls",
        label: "Daftar ruta",
        table: {
          dataSourceId: 1105,
          columns: [
            { key: "nama_kec", label: "Kecamatan", type: "string" },
            { key: "nama_desa", label: "Desa", type: "string" },
            { key: "kode_sls", label: "Kode SLS", type: "string" },
            { key: "nama_sls", label: "SLS", type: "string" },
            { key: "nama_krt", label: "Nama KRT", type: "string" },
            { key: "progres", label: "Progres", type: "string" },
            { key: "hasil_identifikasi_rinci", label: "Hasil Identifikasi", type: "string" }
          ],
          queryConfig: { filters: [], orderBy: "kode_sls", orderDir: "ASC" }
        }
      }
    },
    queryConfig: { filters: [] }
  }
};

const RUTA_SECTION = {
  type: "table",
  title: "Daftar Keluarga/Rumah Tangga",
  tableKey: "t_ruta",
  filterFields: ["tahun", "triwulan", "kode_prov", "kode_kab"],
  props: {
    dataSourceId: 1105,
    requiredFilterIds: [204],
    columns: UPD2_SECTION.props.drilldown.rowDetail.table.columns,
    queryConfig: { filters: [], orderBy: "kode_sls", orderDir: "ASC" }
  }
};

const DUMMY_WIDGETS = [
  {
    i: "w-status",
    name: "Status SLS",
    props: { detail: { sections: [UPD1_SECTION] } }
  },
  {
    i: "w-terendah",
    name: "SLS Terendah",
    props: { detail: { sections: [UPD1_SECTION] } }
  },
  {
    i: "w-hasil",
    name: "Hasil Identifikasi",
    props: { detail: { sections: [UPD2_SECTION, RUTA_SECTION] } }
  }
];

function createDummyFetch(seenUrls = []) {
  return async (urlStr) => {
    seenUrls.push(urlStr);
    const u = new URL(urlStr);
    const path = u.pathname;
    const okJson = (obj) => ({ ok: true, status: 200, json: async () => obj, text: async () => JSON.stringify(obj) });

    if (path === "/api/layouts") return okJson(DUMMY_LAYOUTS);
    if (path === "/api/widgets") return okJson(DUMMY_WIDGETS);
    if (path === "/api/filters/1002") return okJson(DUMMY_FILTERS);
    if (path === "/api/filters/options/201") return okJson({ options: [{ value: "2027", label: "2027" }] });
    if (path === "/api/filters/options/202") return okJson({ options: [{ value: "1", label: "1 (Jan - Mar)" }] });
    if (path === "/api/filters/options/203") return okJson({ options: [{ value: "99", label: "PROVINSI CONTOH" }] });
    if (path === "/api/filters/options/204") return okJson({ options: [{ value: "9901", label: "KAB. CONTOH" }] });

    if (path === "/api/generic/map-explorer") {
      const level = u.searchParams.get("level");
      const parent = u.searchParams.get("parent");
      if (level === "provinsi") {
        return okJson({
          rows: [
            { id_wilayah: "98", nama_wilayah: "PROVINSI KOSONG", v_c0: null, v_c1: null, v_c2: null, v_c3: null, has_children: false },
            { id_wilayah: "99", nama_wilayah: "PROVINSI CONTOH", v_c0: 50, v_c1: 40, v_c2: 32, v_c3: 8, has_children: true }
          ],
          meta: { level, parent, nextLevel: "kabupaten" }
        });
      }
      if (level === "kabupaten" && parent === "99") {
        return okJson({
          rows: [
            { id_wilayah: "9901", nama_wilayah: "KAB. CONTOH", v_c0: 50, v_c1: 40, v_c2: 32, v_c3: 8, has_children: true },
            { id_wilayah: "9902", nama_wilayah: "KAB. LAIN", v_c0: null, v_c1: null, v_c2: null, v_c3: null, has_children: false }
          ],
          meta: { level, parent, nextLevel: "kecamatan" }
        });
      }
      if (level === "kecamatan" && parent === "9901") {
        return okJson({
          rows: [
            { id_wilayah: "9901010", nama_wilayah: "KEC. SUKAMAJU", v_c0: 30, v_c1: 25, v_c2: 20, v_c3: 5, has_children: true },
            { id_wilayah: "9901020", nama_wilayah: "KEC. HARAPAN", v_c0: 20, v_c1: 15, v_c2: 12, v_c3: 3, has_children: true }
          ],
          meta: { level, parent, nextLevel: "desa" }
        });
      }
      if (level === "desa" && parent === "9901010") {
        return okJson({
          rows: [{ id_wilayah: "9901010001", nama_wilayah: "DESA MAKMUR", v_c0: 30, v_c1: 25, v_c2: 20, v_c3: 5, has_children: true }],
          meta: { level, parent, nextLevel: "sls", nextCodeLen: 16 }
        });
      }
      if (level === "desa" && parent === "9901020") {
        return okJson({
          rows: [{ id_wilayah: "9901020001", nama_wilayah: "DESA SEJAHTERA", v_c0: 20, v_c1: 15, v_c2: 12, v_c3: 3, has_children: true }],
          meta: { level, parent, nextLevel: "sls", nextCodeLen: 16 }
        });
      }
      if (level === "sls" && parent === "9901010001") {
        return okJson({
          rows: [
            { id_wilayah: "9901010001000101", nama_wilayah: "RT 001", v_c0: 15, v_c1: 15, v_c2: 12, v_c3: 3, has_children: false },
            { id_wilayah: "9901010001000201", nama_wilayah: "RT 002", v_c0: 15, v_c1: 10, v_c2: 8, v_c3: 2, has_children: false }
          ],
          meta: { level, parent, nextLevel: null }
        });
      }
      if (level === "sls" && parent === "9901020001") {
        return okJson({
          rows: [{ id_wilayah: "9901020001000300", nama_wilayah: "RT 003", v_c0: 20, v_c1: 15, v_c2: 12, v_c3: 3, has_children: false }],
          meta: { level, parent, nextLevel: null }
        });
      }
      return okJson({ rows: [], meta: { level, parent } });
    }

    throw new Error(`Unmocked request: ${path}${u.search}`);
  };
}

test("SchemaDiscoverer deduplicates tables and resolves cascading filters", async () => {
  const api = new DipApiClient({ fetchImpl: createDummyFetch() });
  const discoverer = new SchemaDiscoverer(api, "skprt2027");

  const layouts = await discoverer.getLayouts();
  assert.equal(layouts.length, 3);

  const bundle = await discoverer.getLayoutBundle("spkrt27-pemutakhiran");
  assert.equal(bundle.tables.length, 3);

  const upd1 = bundle.tables.find((t) => t.tableKey === "t_upd1");
  const upd2 = bundle.tables.find((t) => t.tableKey === "t_upd2");
  const ruta = bundle.tables.find((t) => t.tableKey === "t_ruta");

  assert.deepEqual(upd1.widgetSlotIds.sort(), ["w-status", "w-terendah"]);
  assert.deepEqual(getSupportedLevels(upd1), ["provinsi", "kabupaten", "kecamatan", "desa"]);
  assert.deepEqual(getSupportedLevels(upd2), ["provinsi", "kabupaten", "kecamatan", "desa", "sls"]);
  assert.equal(upd2.rowDetailTable?.dataSourceId, 1105);
  assert.equal(ruta.kind, "paginated");

  const values = resolveInitialFilterValues(bundle.filterDefs);
  assert.equal(values.tahun, 2027);
  assert.deepEqual(values.kode_kab, ["9901"]);

  const opts = await discoverer.resolveAllFilterOptions(bundle.filterDefs, values);
  assert.deepEqual(opts.kode_kab, [{ value: "9901", label: "KAB. CONTOH" }]);

  const apiFilters = buildApiFilters(bundle.filterDefs, values, upd2);
  assert.equal(apiFilters.length, 4);
});

test("crawlDrilldownTable crawls down to SLS with codeLen=16 and stitches hierarchy", async () => {
  const seenUrls = [];
  const api = new DipApiClient({ fetchImpl: createDummyFetch(seenUrls) });
  const discoverer = new SchemaDiscoverer(api, "skprt2027");
  const bundle = await discoverer.getLayoutBundle("spkrt27-pemutakhiran");
  const upd2 = bundle.tables.find((t) => t.tableKey === "t_upd2");
  const filterValues = resolveInitialFilterValues(bundle.filterDefs);

  const runner = new QueueRunner({ concurrency: 2, delayMs: 0, maxRetries: 1 });
  const result = await crawlDrilldownTable({
    api,
    runner,
    table: upd2,
    filterDefs: bundle.filterDefs,
    filterValues,
    selectedLevels: ["kabupaten", "kecamatan", "desa", "sls"],
    skipEmpty: true
  });

  assert.equal(result.rowsByLevel.kabupaten.length, 1);
  assert.equal(result.rowsByLevel.kecamatan.length, 2);
  assert.equal(result.rowsByLevel.desa.length, 2);
  assert.equal(result.rowsByLevel.sls.length, 3);

  const firstSls = result.rowsByLevel.sls[0];
  assert.equal(firstSls.kode_prov, "99");
  assert.equal(firstSls.nama_prov, "PROVINSI CONTOH");
  assert.equal(firstSls.kode_kab, "9901");
  assert.equal(firstSls.kode_kec, "9901010");
  assert.equal(firstSls.kode_desa, "9901010001");
  assert.equal(firstSls.kode_sls, "9901010001000101");
  assert.equal(firstSls.eligible__pct, 80);

  const slsUrls = seenUrls.filter((u) => u.includes("level=sls"));
  assert.equal(slsUrls.length, 2);
  assert.ok(slsUrls.every((u) => new URL(u).searchParams.get("codeLen") === "16"));
});

test("crawlPaginatedTable preserves order and QueueRunner retries transient 500s", async () => {
  let failOnce = true;
  const mockFetch = async (urlStr) => {
    const page = Number(new URL(urlStr).searchParams.get("page"));
    if (page === 2 && failOnce) {
      failOnce = false;
      return { ok: false, status: 500, text: async () => "Transient" };
    }
    const map = {
      1: [{ nama_krt: "WARGA_1" }],
      2: [{ nama_krt: "WARGA_2" }],
      3: [{ nama_krt: "WARGA_3" }]
    };
    return {
      ok: true,
      status: 200,
      json: async () => ({ data: map[page], total: 3, page, pageSize: 1, totalPages: 3 })
    };
  };

  const api = new DipApiClient({ fetchImpl: mockFetch });
  const runner = new QueueRunner({ concurrency: 3, delayMs: 0, maxRetries: 2 });
  const table = {
    tableKey: "t_ruta",
    title: "Daftar Ruta",
    dataSourceId: 1105,
    columns: [{ key: "nama_krt", label: "Nama KRT", type: "string" }],
    queryConfig: { filters: [] }
  };

  const res = await crawlPaginatedTable({ api, runner, table, filterDefs: [], filterValues: {}, pageSize: 1 });
  assert.deepEqual(
    res.rows.map((r) => r.nama_krt),
    ["WARGA_1", "WARGA_2", "WARGA_3"]
  );
  assert.equal(failOnce, false);
});

test("officer-allocation template generation, flexible parsing, and Progress_PCL/PML export", async () => {
  // 1. Built-in template parses cleanly
  const tplBytes = await buildAllocationTemplateBytes();
  const parsedTpl = await parseAllocationWorkbook(tplBytes, "template.xlsx");
  assert.equal(parsedTpl.totalSls, 2);
  assert.equal(parsedTpl.totalPml, 1);
  assert.equal(parsedTpl.totalPcl, 2);
  assert.equal(parsedTpl.bySls["9901010001000101"].pml, "Petugas PML 1");

  // 2. Multi-row header workbook with formula id_sls (matching real field templates)
  const customWb = new ExcelJS.Workbook();
  const ws = customWb.addWorksheet("alokasi");
  ws.getRow(1).getCell(1).value = "SURVEI CONTOH";
  ws.getRow(5).values = ["no", "id sls", "PML", "PCL", "email PML", "email PCL", "No Telp PML", "keterangan"];
  ws.getRow(6).values = ["no", "idsls", "pml", "pcl"];
  ws.getRow(7).getCell(1).value = 1;
  ws.getRow(7).getCell(2).value = { formula: 'CONCATENATE("9901","010001000101")', result: "9901010001000101" };
  ws.getRow(7).getCell(3).value = "PML Alpha";
  ws.getRow(7).getCell(4).value = "PCL Satu";
  ws.getRow(7).getCell(7).value = "0811111111";
  ws.getRow(8).values = [2, "9901010001000201", "PML Alpha", "PCL Dua", "", "", "0811111111", ""];
  ws.getRow(9).values = [3, "9901020001000300", "PML Beta", "PCL Tiga", "", "", "0822222222", "CADANGAN"];

  const customBytes = new Uint8Array(await customWb.xlsx.writeBuffer());
  const allocation = await parseAllocationWorkbook(customBytes, "alokasi_contoh.xlsx");
  assert.equal(allocation.totalSls, 3);
  assert.equal(allocation.totalPml, 2);
  assert.equal(allocation.totalPcl, 3);

  // 3. Export with allocation generates Progress_PCL, Progress_PML, and enriches SLS & Ruta
  const api = new DipApiClient({ fetchImpl: createDummyFetch() });
  const discoverer = new SchemaDiscoverer(api, "skprt2027");
  const bundle = await discoverer.getLayoutBundle("spkrt27-pemutakhiran");
  const upd2 = bundle.tables.find((t) => t.tableKey === "t_upd2");
  const ruta = bundle.tables.find((t) => t.tableKey === "t_ruta");
  const filterValues = resolveInitialFilterValues(bundle.filterDefs);

  const runner = new QueueRunner({ concurrency: 2, delayMs: 0 });
  const drillRes = await crawlDrilldownTable({
    api,
    runner,
    table: upd2,
    filterDefs: bundle.filterDefs,
    filterValues,
    selectedLevels: ["kabupaten", "kecamatan", "desa", "sls"],
    skipEmpty: true
  });

  const rutaRes = {
    type: "paginated",
    table: { ...ruta, isRowDetail: true, parentTableKey: "t_upd2" },
    rows: [
      { nama_kec: "KEC. SUKAMAJU", nama_desa: "DESA MAKMUR", kode_sls: "9901010001000101", nama_sls: "RT 001", nama_krt: "A", progres: "Selesai", hasil_identifikasi_rinci: "Eligible" },
      { nama_kec: "KEC. SUKAMAJU", nama_desa: "DESA MAKMUR", kode_sls: "9901010001000101", nama_sls: "RT 001", nama_krt: "B", progres: "Sedang Proses", hasil_identifikasi_rinci: null },
      { nama_kec: "KEC. HARAPAN", nama_desa: "DESA SEJAHTERA", kode_sls: "9901020001000300", nama_sls: "RT 003", nama_krt: "C", progres: "Selesai", hasil_identifikasi_rinci: "Eligible" }
    ]
  };

  const singlePkg = await packageExportResults([{ type: "drilldown", ...drillRes }, rutaRes], {
    outputMode: "single_xlsx",
    allocation
  });

  const outWb = new ExcelJS.Workbook();
  await outWb.xlsx.load(singlePkg.bytes);
  const sheetNames = outWb.worksheets.map((s) => s.name);
  assert.ok(sheetNames.includes("Kab-Kota"));
  assert.ok(sheetNames.includes("SLS"));
  assert.ok(sheetNames.includes("Daftar Ruta"));
  assert.ok(sheetNames.includes("Progres PCL"));
  assert.ok(sheetNames.includes("Progres PML"));
  assert.ok(sheetNames.includes("Info Filter"));
  assert.ok(sheetNames.every((n) => !/t_upd|_/i.test(n)));

  const slsWs = outWb.getWorksheet("SLS");
  assert.equal(slsWs.getRow(3).getCell(9).value, "9901010001000101");
  assert.equal(slsWs.getRow(3).getCell(9).numFmt, "@");
  assert.equal(slsWs.getRow(3).getCell(11).value, "PML Alpha");
  assert.equal(slsWs.getRow(3).getCell(12).value, "PCL Satu");

  const pclWs = outWb.getWorksheet("Progres PCL");
  assert.equal(pclWs.getRow(3).getCell(1).value, "PCL Dua");
  assert.equal(pclWs.getRow(4).getCell(1).value, "PCL Satu");
  // TOTAL row on Progres PCL (2 header rows + 3 PCL rows -> row 6)
  assert.equal(pclWs.getRow(6).getCell(3).value, "TOTAL");
  assert.match(pclWs.getRow(6).getCell(4).value.formula, /^SUM\(D3:D5\)$/);

  // 4. ZIP per Kecamatan filters Progres PCL & Progres PML per Kecamatan
  const zipKec = await packageExportResults([{ type: "drilldown", ...drillRes }, rutaRes], {
    outputMode: "zip_by_kec",
    allocation
  });
  const z = await JSZip.loadAsync(zipKec.bytes);
  assert.deepEqual(Object.keys(z.files).sort(), ["9901010 - KEC. SUKAMAJU.xlsx", "9901020 - KEC. HARAPAN.xlsx"]);

  const kec1Wb = new ExcelJS.Workbook();
  await kec1Wb.xlsx.load(await z.files["9901010 - KEC. SUKAMAJU.xlsx"].async("uint8array"));
  const kec1Pcl = kec1Wb.getWorksheet("Progres PCL");
  // Only 2 PCLs belong to 9901010 (rows 3 and 4, TOTAL at row 5)
  assert.equal(kec1Pcl.getRow(5).getCell(3).value, "TOTAL");

  // 5. Multi-table drilldown export produces readable <=31 char sheets without t_upd prefixes
  const upd1 = bundle.tables.find((t) => t.tableKey === "t_upd1");
  const drillUpd1 = await crawlDrilldownTable({
    api,
    runner,
    table: upd1,
    filterDefs: bundle.filterDefs,
    filterValues,
    selectedLevels: ["kabupaten", "kecamatan", "desa"],
    skipEmpty: true
  });
  const multiPkg = await packageExportResults(
    [
      { type: "drilldown", ...drillUpd1 },
      { type: "drilldown", ...drillRes }
    ],
    { outputMode: "single_xlsx" }
  );
  const multiWb = new ExcelJS.Workbook();
  await multiWb.xlsx.load(multiPkg.bytes);
  const multiSheets = multiWb.worksheets.map((s) => s.name);
  assert.ok(multiSheets.includes("Progres Pemutakhiran - Kab-Kota"));
  assert.ok(multiSheets.includes("Progres Pemutakhiran SLS - Desa"));
  assert.ok(multiSheets.includes("Hasil Identifikasi - Kab-Kota"));
  assert.ok(multiSheets.includes("Hasil Identifikasi RT - SLS"));
  assert.ok(multiSheets.every((n) => n.length <= 31 && !/t_upd/i.test(n)));
});

test("filterExplorerRows filters by status, search, and officer names", () => {
  const table = {
    columns: [
      { key: "target_sls", label: "Target", type: "number" },
      { key: "sls_selesai", label: "Selesai", type: "number", pctBaseKey: "target_sls" },
      { key: "sls_belum", label: "Belum", type: "number" }
    ]
  };
  const rows = [
    { id_wilayah: "9901010001000101", nama_wilayah: "RT 001", pml: "PML Alpha", pcl: "PCL Satu", target_sls: 10, sls_selesai: 10, sls_selesai__pct: 100, sls_belum: 0 },
    { id_wilayah: "9901010001000201", nama_wilayah: "RT 002", pml: "PML Alpha", pcl: "PCL Dua", target_sls: 10, sls_selesai: 4, sls_selesai__pct: 40, sls_belum: 6 },
    { id_wilayah: "9901020001000300", nama_wilayah: "RT 003", pml: "PML Beta", pcl: "PCL Tiga", target_sls: 10, sls_selesai: 0, sls_selesai__pct: 0, sls_belum: 10 }
  ];

  assert.equal(filterExplorerRows(rows, table, { statusMode: "incomplete" }).length, 2);
  assert.equal(filterExplorerRows(rows, table, { statusMode: "zero" }).length, 1);
  assert.equal(filterExplorerRows(rows, table, { pmlFilter: "PML Alpha" }).length, 2);
  assert.equal(filterExplorerRows(rows, table, { pclFilter: "PCL Tiga" }).length, 1);
  assert.equal(filterExplorerRows(rows, table, { search: "pcl dua" }).length, 1);
});

test("FASIH auto-match supports multi-survey and detectFasihMismatches catches vocabulary/stage/quarter/region mismatches", () => {
  const surveys = [
    { id: "s-pes", name: "PES SE2026", description: "Post Enumeration Survey", isActive: true, surveyType: "pencacahan" },
    { id: "s-train", name: "[PELATIHAN] VPKRT27-BL", description: "Latihan", isActive: true, surveyType: "pelatihan" },
    { id: "s-bl", name: "VPKRT27-BL", description: "Pendataan SPKRT 2027 BL", isActive: true, surveyType: "pencacahan" },
    { id: "s-hr", name: "VPKRT27-HR", description: "Pendataan SPKRT 2027 HR", isActive: true, surveyType: "pencacahan" },
    { id: "s-p", name: "VPKRT27-P", description: "Pemutakhiran SPKRT 2027", isActive: true, surveyType: "pencacahan" }
  ];
  const periodsBySurveyId = {
    "s-bl": [{ id: "p-bl-1", name: "Triwulan I", isActive: true }],
    "s-hr": [{ id: "p-hr-1", name: "Triwulan I", isActive: true }],
    "s-p": [
      { id: "p-p-1", name: "Triwulan I", isActive: true },
      { id: "p-p-2", name: "Triwulan II", isActive: false }
    ],
    "s-pes": [{ id: "p-pes-1", name: "Pendataan", isActive: true }],
    "s-train": [{ id: "p-tr-1", name: "Triwulan I", isActive: true }]
  };

  const pendataanCtx = extractDipDomainContext({
    projectType: "skprt2027",
    layout: { slug: "spkrt27-pendataan", name: "Tahap 2 · Pendataan" },
    filterValues: { tahun: 2027, triwulan: ["1"] }
  });
  const autoPendataan = autoSelectSurveysAndPeriods({ surveys, periodsBySurveyId, dipContext: pendataanCtx });
  assert.deepEqual(
    autoPendataan.map((a) => a.surveyId),
    ["s-bl", "s-hr"]
  );

  const updCtx = extractDipDomainContext({
    projectType: "skprt2027",
    layout: { slug: "spkrt27-pemutakhiran", name: "Tahap 1 · Pemutakhiran" },
    filterValues: { tahun: 2027, triwulan: ["1"], kode_kab: ["9901"] }
  });
  const mismatches = detectFasihMismatches({
    selectedTargets: [
      { survey: surveys[0], period: periodsBySurveyId["s-pes"][0] },
      { survey: surveys[1], period: periodsBySurveyId["s-train"][0] },
      { survey: surveys[2], period: { id: "p-bad-q", name: "Triwulan II" } }
    ],
    dipContext: updCtx,
    userInfo: { regionId: ["3201"] },
    filterValues: { kode_kab: ["9901"] }
  });
  const codes = mismatches.map((m) => m.code);
  assert.ok(codes.includes("SURVEY_VOCABULARY_MISMATCH"));
  assert.ok(codes.includes("SURVEY_TRAINING_TYPE"));
  assert.ok(codes.includes("STAGE_MISMATCH"));
  assert.ok(codes.includes("YEAR_MISMATCH"));
  assert.ok(codes.includes("PERIOD_QUARTER_MISMATCH"));
  assert.ok(codes.includes("REGION_SCOPE_MISMATCH"));
});

test("FasihApiClient & crawlFasihTargets handle >=950 sharding, ALL target/tambahan rows, officer resolution, and Excel/ZIP merge", async () => {
  const seenRequests = [];

  function makeFasihRecord({ id, kodeSls, noKeluarga, nama, status, isTarget = true, pclUid = "u-pcl-1", pmlUid = "u-pml-1", pclName = "PCL Satu" }) {
    const prov = kodeSls.slice(0, 2);
    const kab = kodeSls.slice(0, 4);
    const kec = kodeSls.slice(0, 7);
    const desa = kodeSls.slice(0, 10);
    return {
      id,
      codeIdentity: `${kodeSls} - ${noKeluarga}`,
      assignmentStatusAlias: status,
      isTarget,
      sourceFrom: isTarget ? "PRELIST" : "CAPI",
      data1: nama,
      data2: "JL. CONTOH",
      data3: String(noKeluarga),
      currentUserId: pclUid,
      currentUserFullname: pclName,
      currentUserUsername: `${pclUid}@bps.go.id`,
      currentUserSurveyRoleName: "Pencacah",
      assignmentResponsibility: [
        { currentUserId: pmlUid, currentSurveyRoleName: "Pengawas" },
        { currentUserId: pclUid, currentSurveyRoleName: "Pencacah" }
      ],
      sumError: status.includes("REJECT") ? 2 : 0,
      sumRemark: status.includes("REJECT") ? 1 : 0,
      sumClean: status.includes("COMPLETED") ? 1 : 0,
      dateModified: "2026-12-10T10:00:00Z",
      region: {
        level1: {
          code: prov,
          fullCode: prov,
          name: "PROVINSI CONTOH",
          level2: {
            code: kab.slice(2),
            fullCode: kab,
            name: "KAB. CONTOH",
            level3: {
              code: kec.slice(4),
              fullCode: kec,
              name: kec === "9901010" ? "KEC. SUKAMAJU" : "KEC. HARAPAN",
              level4: {
                code: desa.slice(7),
                fullCode: desa,
                name: kec === "9901010" ? "DESA MAKMUR" : "DESA SEJAHTERA",
                level5: {
                  code: kodeSls.slice(10, 14),
                  fullCode: kodeSls.slice(0, 14),
                  name: "RT",
                  level6: {
                    code: kodeSls.slice(14, 16),
                    fullCode: kodeSls,
                    name: kodeSls.endsWith("0101") ? "RT 001" : kodeSls.endsWith("0201") ? "RT 002" : "RT 003"
                  }
                }
              }
            }
          }
        }
      }
    };
  }

  const fasihRecordsAll = [
    makeFasihRecord({ id: "a-1", kodeSls: "9901010001000101", noKeluarga: 1, nama: "BUDI", status: "OPEN", isTarget: true }),
    makeFasihRecord({ id: "a-2", kodeSls: "9901010001000101", noKeluarga: 2, nama: "SITI (BARU)", status: "DRAFT", isTarget: false }),
    makeFasihRecord({ id: "a-3", kodeSls: "9901010001000101", noKeluarga: 3, nama: "ANDI", status: "REJECTED BY Pengawas", isTarget: true }),
    makeFasihRecord({ id: "a-4", kodeSls: "9901010001000201", noKeluarga: 1, nama: "RINA", status: "SUBMITTED BY Pencacah", isTarget: true, pclUid: "u-pcl-2", pclName: "PCL Dua" }),
    makeFasihRecord({ id: "a-5", kodeSls: "9901020001000300", noKeluarga: 1, nama: "DEDI", status: "COMPLETED BY Pengawas", isTarget: true, pclUid: "u-pcl-3", pmlUid: "u-pml-2", pclName: "PCL Tiga" })
  ];

  const fasihFetch = async (urlStr, init) => {
    const u = new URL(urlStr);
    const body = init?.body ? JSON.parse(init.body) : {};
    seenRequests.push({ path: u.pathname, body });
    const okJson = (obj) => ({ ok: true, status: 200, json: async () => obj, text: async () => JSON.stringify(obj) });

    if (u.pathname === "/app/api/survey/api/v1/surveys/surv-vpkrt") {
      return okJson({
        success: true,
        data: {
          id: "surv-vpkrt",
          name: "VPKRT27-P",
          regionGroupId: "grp-1",
          surveyTemplates: [{ mode: "CAPI", templateId: "tpl-vpkrt" }]
        }
      });
    }
    if (u.pathname === "/app/api/assignment-sync/api/mobile/template/custom-data/tpl-vpkrt") {
      return okJson({
        success: true,
        data: {
          data1: { dataKey: "nama_principal", columnName: "Nama Keluarga" },
          data2: { dataKey: "alamat", columnName: "Alamat" },
          data3: { dataKey: "no_keluarga", columnName: "No Keluarga" }
        }
      });
    }
    if (u.pathname === "/app/api/survey/api/v1/users/myinfo") {
      return okJson({
        success: true,
        data: { regionId: ["9901"], surveyRole: { smallestAreaOrder: 2 } }
      });
    }
    if (u.pathname === "/app/api/analytic/api/v2/assignment/datatable-all-user-survey-periode-aggregation") {
      return okJson({
        searchAggregation: [
          { keyAggregation: "OPEN", docCount: 1 },
          { keyAggregation: "DRAFT", docCount: 1 },
          { keyAggregation: "REJECTED BY Pengawas", docCount: 1 },
          { keyAggregation: "SUBMITTED BY Pencacah", docCount: 1 },
          { keyAggregation: "COMPLETED BY Pengawas", docCount: 1 }
        ]
      });
    }
    if (u.pathname === "/app/api/region/api/v1/region/custom-by-smallest-code-and-level") {
      return okJson({
        success: true,
        data: {
          level1: {
            id: "r1",
            fullCode: "99",
            code: "99",
            name: "PROVINSI CONTOH",
            level2: { id: "r2", fullCode: "9901", code: "01", name: "KAB. CONTOH" }
          }
        }
      });
    }
    if (u.pathname === "/app/api/region/api/v1/region/level3") {
      return okJson({
        data: [
          { id: "k0", code: "000", fullCode: "9901000", name: "DUMMY" },
          { id: "k1", code: "010", fullCode: "9901010", name: "KEC. SUKAMAJU" },
          { id: "k2", code: "020", fullCode: "9901020", name: "KEC. HARAPAN" }
        ]
      });
    }
    if (u.pathname === "/app/api/analytic/api/v2/assignment/datatable-all-user-survey-periode") {
      const extra = body.assignmentExtraParam || {};
      assert.equal(extra.filterTargetType, "ALL");
      if (!extra.region3Id) {
        return okJson({ searchData: [], totalHit: 1200 });
      }
      if (extra.region3Id === "k1") {
        const subset = fasihRecordsAll.filter((r) => r.id !== "a-5");
        const start = body.start || 0;
        const len = body.length || 100;
        return okJson({ searchData: subset.slice(start, start + len), totalHit: subset.length });
      }
      if (extra.region3Id === "k2") {
        return okJson({ searchData: [fasihRecordsAll[4]], totalHit: 1 });
      }
    }
    if (u.pathname === "/app/api/assignment-general/api/assignment-responsibility/get-structure-approval") {
      const aid = u.searchParams.get("assignmentId");
      const pmlName = aid === "a-5" ? "PML Beta" : "PML Alpha";
      return okJson({
        success: true,
        data: [{ currentSurveyRoleName: "Pengawas", fullname: pmlName, email: `${pmlName.toLowerCase()}@bps.go.id` }]
      });
    }
    throw new Error(`Unmocked FASIH request: ${u.pathname}`);
  };

  const fasihApi = new FasihApiClient({ fetchImpl: fasihFetch });
  const runner = new QueueRunner({ concurrency: 2, delayMs: 0, maxRetries: 1 });
  const fasihData = await crawlFasihTargets({
    api: fasihApi,
    runner,
    targets: [
      {
        survey: { id: "surv-vpkrt", name: "VPKRT27-P" },
        period: { id: "per-1", name: "Triwulan I", templateId: "tpl-vpkrt" }
      }
    ],
    filterValues: { kode_kab: ["9901"] },
    filterTargetType: "ALL",
    pageSize: 2,
    resolveOfficers: true
  });

  assert.equal(fasihData.records.length, 5);
  assert.equal(fasihData.byLevel.kabupaten.get("9901").fasih_total, 5);
  assert.equal(fasihData.byLevel.kabupaten.get("9901").fasih_open, 1);
  assert.equal(fasihData.byLevel.kabupaten.get("9901").fasih_draft, 1);
  assert.equal(fasihData.byLevel.kabupaten.get("9901").fasih_submit, 1);
  assert.equal(fasihData.byLevel.kabupaten.get("9901").fasih_reject, 1);
  assert.equal(fasihData.byLevel.kabupaten.get("9901").fasih_completed, 1);
  assert.equal(fasihData.byLevel.kabupaten.get("9901").fasih_tambahan, 1);
  assert.equal(fasihData.records.find((r) => r.id === "a-2").isTarget, false);
  assert.equal(fasihData.records.find((r) => r.id === "a-1").pml, "PML Alpha");
  assert.equal(fasihData.records.find((r) => r.id === "a-5").pml, "PML Beta");
  assert.equal(classifyFasihStatus("REJECTED BY Pengawas"), "reject");

  // Verify filterFasihRecords handles reject & tambahan filtering
  assert.equal(filterFasihRecords(fasihData.records, { statusFilter: "reject" }).length, 1);
  assert.equal(filterFasihRecords(fasihData.records, { targetFilter: "tambahan" }).length, 1);

  // Combine with DIP crawl + Excel export + ZIP by Kec
  const dipApi = new DipApiClient({ fetchImpl: createDummyFetch() });
  const discoverer = new SchemaDiscoverer(dipApi, "skprt2027");
  const bundle = await discoverer.getLayoutBundle("spkrt27-pemutakhiran");
  const upd2 = bundle.tables.find((t) => t.tableKey === "t_upd2");
  const filterValues = resolveInitialFilterValues(bundle.filterDefs);
  const drillRes = await crawlDrilldownTable({
    api: dipApi,
    runner,
    table: upd2,
    filterDefs: bundle.filterDefs,
    filterValues,
    selectedLevels: ["kabupaten", "kecamatan", "desa", "sls"],
    skipEmpty: true
  });

  const combinedPkg = await packageExportResults([{ type: "drilldown", ...drillRes }], {
    outputMode: "single_xlsx",
    fasihData
  });
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(combinedPkg.bytes);
  const sheetNames = wb.worksheets.map((s) => s.name);
  assert.ok(sheetNames.includes("SLS"));
  assert.ok(sheetNames.includes("Daftar FASIH"));
  assert.ok(sheetNames.includes("Progres PCL"));
  assert.ok(sheetNames.includes("Progres PML"));
  assert.ok(sheetNames.includes("Info Filter"));
  assert.ok(sheetNames.every((n) => !n.includes("_")));

  const slsWs = wb.getWorksheet("SLS");
  const slsHeaders = [];
  slsWs.getRow(2).eachCell((cell, colNum) => {
    slsHeaders[colNum] = cell.value;
  });
  assert.ok(slsHeaders.includes("Total FASIH"));
  assert.ok(slsHeaders.includes("Reject"));
  assert.ok(slsHeaders.includes("Selesai/Disetujui"));

  const daftarWs = wb.getWorksheet("Daftar FASIH");
  const daftarHeaders = [];
  daftarWs.getRow(1).eachCell((cell, colNum) => {
    daftarHeaders[colNum] = cell.value;
  });
  assert.ok(daftarHeaders.includes("Kode Identitas"));
  assert.ok(daftarHeaders.includes("Nama Keluarga"));
  assert.ok(daftarHeaders.includes("Cakupan"));
  assert.ok(daftarHeaders.includes("Jumlah Error"));
  assert.equal(daftarWs.rowCount, 6); // 1 header + 5 rows

  // Verify ZIP by Kec splits Daftar FASIH cleanly & standalone FASIH export works
  const zipKec = await packageExportResults([], {
    outputMode: "zip_by_kec",
    fasihData
  });
  const z = await JSZip.loadAsync(zipKec.bytes);
  assert.deepEqual(Object.keys(z.files).sort(), ["9901010 - KEC. SUKAMAJU.xlsx", "9901020 - KEC. HARAPAN.xlsx"]);
});
