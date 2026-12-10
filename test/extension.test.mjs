import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import JSZip from "jszip";

import { DipApiClient, QueueRunner } from "../src/lib/api-client.js";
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
  assert.ok(sheetNames.includes("t_upd2_SLS"));
  assert.ok(sheetNames.includes("t_upd2_Daftar_Ruta"));
  assert.ok(sheetNames.includes("Progress_PCL"));
  assert.ok(sheetNames.includes("Progress_PML"));
  assert.ok(sheetNames.includes("Info_Filter"));

  const slsWs = outWb.getWorksheet("t_upd2_SLS");
  assert.equal(slsWs.getRow(3).getCell(9).value, "9901010001000101");
  assert.equal(slsWs.getRow(3).getCell(9).numFmt, "@");
  assert.equal(slsWs.getRow(3).getCell(11).value, "PML Alpha");
  assert.equal(slsWs.getRow(3).getCell(12).value, "PCL Satu");

  const pclWs = outWb.getWorksheet("Progress_PCL");
  assert.equal(pclWs.getRow(3).getCell(1).value, "PCL Dua");
  assert.equal(pclWs.getRow(4).getCell(1).value, "PCL Satu");
  // TOTAL row on Progress_PCL (2 header rows + 3 PCL rows -> row 6)
  assert.equal(pclWs.getRow(6).getCell(3).value, "TOTAL");
  assert.match(pclWs.getRow(6).getCell(4).value.formula, /^SUM\(D3:D5\)$/);

  // 4. ZIP per Kecamatan filters Progress_PCL & Progress_PML per Kecamatan
  const zipKec = await packageExportResults([{ type: "drilldown", ...drillRes }, rutaRes], {
    outputMode: "zip_by_kec",
    allocation
  });
  const z = await JSZip.loadAsync(zipKec.bytes);
  assert.deepEqual(Object.keys(z.files).sort(), ["9901010_KEC._SUKAMAJU.xlsx", "9901020_KEC._HARAPAN.xlsx"]);

  const kec1Wb = new ExcelJS.Workbook();
  await kec1Wb.xlsx.load(await z.files["9901010_KEC._SUKAMAJU.xlsx"].async("uint8array"));
  const kec1Pcl = kec1Wb.getWorksheet("Progress_PCL");
  // Only 2 PCLs belong to 9901010 (rows 3 and 4, TOTAL at row 5)
  assert.equal(kec1Pcl.getRow(5).getCell(3).value, "TOTAL");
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
