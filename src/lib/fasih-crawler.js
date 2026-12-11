export const FASIH_STATUS_KEYS = ["open", "draft", "submit", "reject", "completed", "other"];

export const FASIH_STATUS_LABELS = {
  open: "Open",
  draft: "Draft",
  submit: "Submit",
  reject: "Reject",
  completed: "Selesai/Disetujui",
  other: "Lainnya"
};

export const FASIH_METRIC_COLUMNS = [
  { key: "fasih_total", label: "Total FASIH", type: "number", group: "Status FASIH-SM" },
  { key: "fasih_open", label: "Open", type: "number", group: "Status FASIH-SM", pctBaseKey: "fasih_total" },
  { key: "fasih_draft", label: "Draft", type: "number", group: "Status FASIH-SM", pctBaseKey: "fasih_total" },
  { key: "fasih_submit", label: "Submit", type: "number", group: "Status FASIH-SM", pctBaseKey: "fasih_total" },
  { key: "fasih_reject", label: "Reject", type: "number", group: "Status FASIH-SM", pctBaseKey: "fasih_total" },
  { key: "fasih_completed", label: "Selesai/Disetujui", type: "number", group: "Status FASIH-SM", pctBaseKey: "fasih_total" }
];

const ROMAN_QUARTERS = { "1": "I", "2": "II", "3": "III", "4": "IV" };

/**
 * Normalize raw FASIH assignmentStatusAlias into canonical status buckets.
 */
export function classifyFasihStatus(rawStatus) {
  const s = String(rawStatus || "").trim().toUpperCase();
  if (!s || s === "OPEN") return "open";
  if (s.includes("REJECT")) return "reject";
  if (s.includes("DRAFT")) return "draft";
  if (s.includes("SUBMIT") || s.includes("TERKIRIM")) return "submit";
  if (s.includes("COMPLETE") || s.includes("APPROV") || s.includes("EDITED")) return "completed";
  if (s.includes("OPEN")) return "open";
  return "other";
}

export function createEmptyFasihCounts() {
  return {
    fasih_total: 0,
    fasih_open: 0,
    fasih_draft: 0,
    fasih_submit: 0,
    fasih_reject: 0,
    fasih_completed: 0,
    fasih_other: 0,
    fasih_target: 0,
    fasih_tambahan: 0
  };
}

/**
 * Extract DIP domain vocabulary and filter context for survey auto-matching and mismatch checks.
 */
export function extractDipDomainContext({ projectType = "skprt2027", layout = null, filterValues = {} } = {}) {
  const combined = `${projectType || ""} ${layout?.slug || ""} ${layout?.name || ""}`;
  const isSpkrt = /skprt|spkrt|vpkrt/i.test(combined);
  const yearMatch = combined.match(/(20\d{2})/);
  const year = String(filterValues?.tahun || yearMatch?.[1] || "");

  const isPemutakhiran = /pemutakhiran|upd/i.test(combined);
  const isPendataan = /pendataan/i.test(combined);
  const stage = isPemutakhiran ? "pemutakhiran" : isPendataan ? "pendataan" : null;

  const rawTw = filterValues?.triwulan;
  const twList = Array.isArray(rawTw) ? rawTw.map(String).filter(Boolean) : rawTw ? [String(rawTw)] : [];

  return {
    projectType,
    label: isSpkrt ? `SPKRT${year ? ` ${year}` : ""}` : projectType || "DIP",
    family: isSpkrt ? "SPKRT" : null,
    familyPatterns: isSpkrt ? [/spkrt/i, /skprt/i, /vpkrt/i] : [],
    year,
    stage,
    triwulanList: twList
  };
}

function isSurveyMatchingFamily(survey, dipContext) {
  if (!dipContext?.familyPatterns?.length) return true;
  const hay = `${survey?.name || ""} ${survey?.description || ""}`;
  return dipContext.familyPatterns.some((re) => re.test(hay));
}

function isTrainingSurvey(survey) {
  const typeLow = String(survey?.surveyType || "").toLowerCase();
  const hay = `${survey?.name || ""} ${survey?.description || ""}`;
  return typeLow === "pelatihan" || typeLow === "ujicoba" || /\[(pelatihan|ujicoba|latihan)\]/i.test(hay);
}

function parsePeriodQuarterNumber(periodName) {
  const txt = String(periodName || "");
  const mNum = txt.match(/(?:triwulan|tw)\s*([1-4])\b/i);
  if (mNum) return mNum[1];
  const mRoman = txt.match(/(?:triwulan|tw)\s*(iv|iii|ii|i)\b/i);
  if (mRoman) {
    const map = { i: "1", ii: "2", iii: "3", iv: "4" };
    return map[mRoman[1].toLowerCase()] || null;
  }
  return null;
}

/**
 * Pick best period from a survey's period list given DIP quarter filters.
 */
export function pickMatchingPeriod(periods, dipContext) {
  const list = Array.isArray(periods) ? periods : [];
  if (list.length === 0) return null;

  const activeOnly = list.filter((p) => p.isActive || String(p.status || "").toUpperCase() === "ACTIVE");
  const pool = activeOnly.length > 0 ? activeOnly : list;

  if (dipContext?.triwulanList?.length === 1) {
    const wantQ = String(dipContext.triwulanList[0]);
    const matched = pool.find((p) => parsePeriodQuarterNumber(p.name) === wantQ);
    if (matched) return matched;
  }

  return pool[0];
}

/**
 * Auto-select one or more matching FASIH surveys & periods for the current DIP tab.
 */
export function autoSelectSurveysAndPeriods({ surveys, periodsBySurveyId, dipContext }) {
  const list = Array.isArray(surveys) ? surveys : [];
  const scored = list.map((s) => {
    const hay = `${s.name || ""} ${s.description || ""}`;
    const famOk = isSurveyMatchingFamily(s, dipContext);
    const train = isTrainingSurvey(s);
    const active = s.isActive !== false;

    let stageBonus = 0;
    if (dipContext?.stage === "pemutakhiran") {
      if (/pemutakhiran|vpkrt\d*-p\b/i.test(hay)) stageBonus = 20;
      else if (/pendataan|vpkrt\d*-(bl|hr|kk|lk|s)\b/i.test(hay)) stageBonus = -10;
    } else if (dipContext?.stage === "pendataan") {
      if (/pendataan|vpkrt\d*-(bl|hr|kk|lk|s)\b/i.test(hay)) stageBonus = 20;
      else if (/pemutakhiran|vpkrt\d*-p\b/i.test(hay)) stageBonus = -10;
    }

    const score = (famOk ? 100 : 0) + (active ? 10 : -30) + (!train ? 10 : -40) + stageBonus;
    return { survey: s, famOk, train, active, stageBonus, score };
  });

  const famMatches = scored.filter((x) => x.famOk && x.active && !x.train);
  let chosen = famMatches.filter((x) => x.stageBonus >= 0);
  if (chosen.length === 0) chosen = famMatches;

  return chosen.map((c) => {
    const periods = periodsBySurveyId?.[c.survey.id] || [];
    const period = pickMatchingPeriod(periods, dipContext);
    return {
      surveyId: c.survey.id,
      survey: c.survey,
      periodId: period?.id || "",
      period
    };
  });
}

/**
 * Detect vocabulary, stage, year, quarter, and region mismatches between DIP context and FASIH selection.
 */
export function detectFasihMismatches({ selectedTargets = [], dipContext, userInfo = null, filterValues = {} }) {
  const warnings = [];
  if (!selectedTargets || selectedTargets.length === 0) {
    if (dipContext?.family) {
      warnings.push({
        level: "warn",
        code: "NO_SURVEY_SELECTED",
        message: `Belum ada survei FASIH bertema ${dipContext.label} yang dipilih.`
      });
    }
    return warnings;
  }

  for (const tgt of selectedTargets) {
    const s = tgt.survey;
    if (!s) continue;
    const hay = `${s.name || ""} ${s.description || ""}`;

    if (dipContext?.family && !isSurveyMatchingFamily(s, dipContext)) {
      warnings.push({
        level: "warn",
        code: "SURVEY_VOCABULARY_MISMATCH",
        message: `Survei FASIH "${s.name}" bukan kosakata ${dipContext.label} — cek apakah Anda salah memilih survei.`
      });
    }

    if (isTrainingSurvey(s)) {
      warnings.push({
        level: "warn",
        code: "SURVEY_TRAINING_TYPE",
        message: `Survei FASIH "${s.name}" bertipe ${s.surveyType || "pelatihan/ujicoba"}, bukan survei pencacahan utama.`
      });
    }

    if (dipContext?.stage === "pemutakhiran" && /pendataan|vpkrt\d*-(bl|hr|kk|lk|s)\b/i.test(hay) && !/pemutakhiran/i.test(hay)) {
      warnings.push({
        level: "warn",
        code: "STAGE_MISMATCH",
        message: `Tab DIP aktif adalah Pemutakhiran, sedangkan survei FASIH "${s.name}" mengarah ke tahap Pendataan.`
      });
    } else if (dipContext?.stage === "pendataan" && (/pemutakhiran|vpkrt\d*-p\b/i.test(hay)) && !/pendataan/i.test(hay)) {
      warnings.push({
        level: "warn",
        code: "STAGE_MISMATCH",
        message: `Tab DIP aktif adalah Pendataan, sedangkan survei FASIH "${s.name}" mengarah ke tahap Pemutakhiran.`
      });
    }

    if (dipContext?.year) {
      const explicitYears = [...new Set([...hay.matchAll(/(?:^|\D)(20\d{2})(?=\D|$)/g)].map((m) => m[1]))];
      if (explicitYears.length > 0 && !explicitYears.includes(dipContext.year)) {
        warnings.push({
          level: "warn",
          code: "YEAR_MISMATCH",
          message: `Tahun pada survei FASIH "${s.name}" (${explicitYears.join(", ")}) berbeda dengan filter tahun DIP (${dipContext.year}).`
        });
      }
    }

    if (tgt.period && dipContext?.triwulanList?.length === 1) {
      const wantQ = dipContext.triwulanList[0];
      const periodQ = parsePeriodQuarterNumber(tgt.period.name);
      if (periodQ && periodQ !== wantQ) {
        warnings.push({
          level: "warn",
          code: "PERIOD_QUARTER_MISMATCH",
          message: `Periode FASIH "${tgt.period.name}" (Triwulan ${ROMAN_QUARTERS[periodQ] || periodQ}) berbeda dengan filter DIP (Triwulan ${ROMAN_QUARTERS[wantQ] || wantQ}).`
        });
      }
    }
  }

  const userRegions = Array.isArray(userInfo?.regionId) ? userInfo.regionId.map(String).filter(Boolean) : [];
  const kabFilter = Array.isArray(filterValues?.kode_kab) ? filterValues.kode_kab.map(String).filter(Boolean) : [];
  const provFilter = Array.isArray(filterValues?.kode_prov) ? filterValues.kode_prov.map(String).filter(Boolean) : [];
  const desiredRegions = kabFilter.length > 0 ? kabFilter : provFilter;

  if (userRegions.length > 0 && desiredRegions.length > 0) {
    const hasOverlap = desiredRegions.some((want) =>
      userRegions.some((ur) => want.startsWith(ur) || ur.startsWith(want))
    );
    if (!hasOverlap) {
      warnings.push({
        level: "warn",
        code: "REGION_SCOPE_MISMATCH",
        message: `Wilayah akun FASIH-SM (${userRegions.join(", ")}) tidak cocok dengan filter wilayah DIP (${desiredRegions.join(", ")}).`
      });
    }
  }

  return warnings;
}

/**
 * Extract level1..level6 codes and names from a FASIH datatable record.
 */
export function extractFasihRegion(record) {
  const levels = {};
  let cur = record?.region?.level1;
  let lvl = 1;
  while (cur && typeof cur === "object" && lvl <= 6) {
    levels[lvl] = {
      id: String(cur.id || ""),
      code: String(cur.code || ""),
      fullCode: String(cur.fullCode || ""),
      name: String(cur.name || "")
    };
    lvl += 1;
    cur = cur[`level${lvl}`];
  }

  const l1 = levels[1] || {};
  const l2 = levels[2] || {};
  const l3 = levels[3] || {};
  const l4 = levels[4] || {};
  const l5 = levels[5] || {};
  const l6 = levels[6] || {};

  let full16 = l6.fullCode || (l5.fullCode ? `${l5.fullCode}00` : "");
  if (!full16) {
    const codeId = String(record?.codeIdentity || "");
    const m = codeId.match(/^(\d{14,16})/);
    if (m) full16 = m[1].padEnd(16, "0").slice(0, 16);
  }

  const kode_prov = l1.fullCode || (full16.length >= 2 ? full16.slice(0, 2) : "");
  const kode_kab = l2.fullCode || (full16.length >= 4 ? full16.slice(0, 4) : "");
  const kode_kec = l3.fullCode || (full16.length >= 7 ? full16.slice(0, 7) : "");
  const kode_desa = l4.fullCode || (full16.length >= 10 ? full16.slice(0, 10) : "");
  const kode_sls = full16 || l5.fullCode || "";

  return {
    kode_prov,
    nama_prov: l1.name || "",
    kode_kab,
    nama_kab: l2.name || "",
    kode_kec,
    nama_kec: l3.name || "",
    kode_desa,
    nama_desa: l4.name || "",
    kode_sls,
    nama_sls: l6.name || l5.name || ""
  };
}

function buildOfficerDirectoryFromRecords(records) {
  const dir = new Map();
  for (const rec of records || []) {
    const uid = String(rec.currentUserId || "").trim();
    const fullname = String(rec.currentUserFullname || "").trim();
    const username = String(rec.currentUserUsername || "").trim();
    const role = String(rec.currentUserSurveyRoleName || "").trim();
    if (uid && (fullname || username)) {
      const prev = dir.get(uid);
      if (!prev || (fullname && !prev.fullname)) {
        dir.set(uid, { fullname: fullname || username, username, email: username, role });
      }
    }
  }
  return dir;
}

async function resolveMissingOfficers({ api, runner, records, dir }) {
  const recordByAid = new Map();
  const missingUidToAid = new Map();

  for (const rec of records) {
    const aid = String(rec.id || "").trim();
    if (!aid) continue;
    recordByAid.set(aid, rec);
    for (const ar of rec.assignmentResponsibility || []) {
      const uid = String(ar.currentUserId || "").trim();
      if (uid && !dir.has(uid) && !missingUidToAid.has(uid)) {
        missingUidToAid.set(uid, aid);
      }
    }
  }

  if (missingUidToAid.size === 0) return;

  const entries = [...missingUidToAid.entries()];
  await runner.processDynamic(entries, async ([uid, aid]) => {
    if (dir.has(uid)) return;
    let chain = [];
    try {
      const res = await runner.runWithRetry((signal) => api.getStructureApproval(aid, signal), `Petugas ${uid.slice(0, 8)}`);
      chain = Array.isArray(res?.data) ? res.data : Array.isArray(res) ? res : [];
    } catch (err) {
      if (err?.fatal) throw err;
      return;
    }

    const rec = recordByAid.get(aid) || {};
    const roleUids = new Map();
    for (const ar of rec.assignmentResponsibility || []) {
      const rLow = String(ar.currentSurveyRoleName || "").trim().toLowerCase();
      const arUid = String(ar.currentUserId || "").trim();
      if (!rLow || !arUid) continue;
      if (!roleUids.has(rLow)) roleUids.set(rLow, []);
      if (!roleUids.get(rLow).includes(arUid)) roleUids.get(rLow).push(arUid);
    }

    for (const item of chain) {
      const rName = String(item.currentSurveyRoleName || "").trim();
      const candidates = roleUids.get(rName.toLowerCase()) || [];
      if (candidates.length !== 1) continue;
      const targetUid = candidates[0];
      const fullname = String(item.fullname || item.username || item.email || "").trim();
      const email = String(item.email || item.username || "").trim();
      const username = String(item.username || email).trim();
      if (fullname || email) {
        dir.set(targetUid, { fullname: fullname || email, username, email, role: rName });
      }
    }
  });
}

function resolveRowOfficers(rec, dir, allocation) {
  let pclUid = "";
  let pmlUid = "";
  for (const ar of rec.assignmentResponsibility || []) {
    const rLow = String(ar.currentSurveyRoleName || "").trim().toLowerCase();
    const uid = String(ar.currentUserId || "").trim();
    if (rLow === "pencacah" && uid) pclUid = uid;
    else if (rLow === "pengawas" && uid) pmlUid = uid;
  }

  const curUid = String(rec.currentUserId || "").trim();
  const curRole = String(rec.currentUserSurveyRoleName || "").trim().toLowerCase();
  const curName = String(rec.currentUserFullname || "").trim();
  const curEmail = String(rec.currentUserUsername || "").trim();

  if (!pclUid && curRole === "pencacah" && curUid) pclUid = curUid;
  if (!pmlUid && curRole === "pengawas" && curUid) pmlUid = curUid;

  const pclInfo = dir.get(pclUid) || {};
  const pmlInfo = dir.get(pmlUid) || {};
  const allocInfo = allocation?.bySls?.[rec.kode_sls] || null;

  const pcl = pclInfo.fullname || (curRole === "pencacah" ? curName || curEmail : "") || allocInfo?.pcl || "";
  const pml = pmlInfo.fullname || (curRole === "pengawas" ? curName || curEmail : "") || allocInfo?.pml || "";

  return {
    pcl: pcl || "-",
    pml: pml || "-",
    pcl_email: pclInfo.email || (curRole === "pencacah" ? curEmail : "") || allocInfo?.email_pcl || "",
    pml_email: pmlInfo.email || (curRole === "pengawas" ? curEmail : "") || allocInfo?.email_pml || ""
  };
}

function normalizeCustomDataColumns(cdData) {
  if (!cdData || typeof cdData !== "object") return [];
  const cols = [];
  for (let i = 1; i <= 10; i += 1) {
    const key = `data${i}`;
    const entry = cdData[key];
    if (entry && typeof entry === "object") {
      cols.push({
        key,
        dataKey: String(entry.dataKey || key),
        columnName: String(entry.columnName || key)
      });
    }
  }
  return cols;
}

function passesDesiredRegionFilter(level, fullCode, filterValues) {
  if (!fullCode) return true;
  const provFilter = Array.isArray(filterValues?.kode_prov) ? filterValues.kode_prov.map(String).filter(Boolean) : [];
  const kabFilter = Array.isArray(filterValues?.kode_kab) ? filterValues.kode_kab.map(String).filter(Boolean) : [];

  if (level === 1 && provFilter.length > 0) {
    return provFilter.includes(String(fullCode));
  }
  if (level === 2 && kabFilter.length > 0) {
    return kabFilter.includes(String(fullCode));
  }
  if (level >= 3 && kabFilter.length > 0) {
    return kabFilter.some((k) => String(fullCode).startsWith(k));
  }
  if (level >= 2 && provFilter.length > 0) {
    return provFilter.some((p) => String(fullCode).startsWith(p));
  }
  return true;
}

async function paginateDatatableShard({
  api,
  runner,
  surveyPeriodId,
  extraRegionParams,
  pageSize,
  filterTargetType,
  errorStatusType,
  allowTruncatedAtCap = false,
  labelPrefix = "",
  stats,
  onProgress
}) {
  const collected = [];
  let start = 0;
  let totalHit = 0;

  while (start < 999) {
    const res = await runner.runWithRetry(
      (signal) =>
        api.queryDatatableAssignments(
          {
            surveyPeriodId,
            start,
            length: pageSize,
            filterTargetType,
            errorStatusType,
            extraRegionParams
          },
          signal
        ),
      `${labelPrefix || "FASIH"} (start=${start})`
    );
    stats.requestsDone += 1;

    const rows = Array.isArray(res?.searchData) ? res.searchData : Array.isArray(res?.data) ? res.data : [];
    if (start === 0) {
      totalHit = Number(res?.totalHit ?? res?.recordsTotal ?? rows.length) || 0;
      if (totalHit >= 950 && !allowTruncatedAtCap) {
        return { rows: [], totalHit };
      }
    }

    if (rows.length === 0) break;
    collected.push(...rows);
    start += rows.length;
    stats.rowsCollected += rows.length;
    stats.currentLabel = `${labelPrefix} · ${stats.rowsCollected} baris`;
    onProgress?.({ ...stats });

    if (totalHit > 0 && start >= totalHit) break;
    if (rows.length < pageSize) break;
  }

  return { rows: collected, totalHit };
}

/**
 * Crawl a single FASIH-SM survey & surveyPeriodId with recursive regional sharding (<999 row limit).
 */
export async function crawlFasihSurveyPeriod({
  api,
  runner,
  survey,
  period,
  filterValues = {},
  filterTargetType = "ALL",
  errorStatusType = -1,
  pageSize = 100,
  resolveOfficers = true,
  allocation = null,
  onProgress = null
}) {
  const surveyId = survey?.id || "";
  const surveyName = survey?.name || surveyId || "FASIH";
  const periodId = period?.id || "";
  const periodName = period?.name || periodId;

  const stats = {
    requestsDone: 0,
    requestsQueued: 1,
    rowsCollected: 0,
    expectedTotal: 0,
    currentLabel: `Menyiapkan ${surveyName}...`
  };
  onProgress?.({ ...stats });

  // 1. Metadata: survey detail -> template custom-data, user myinfo, aggregation
  let regionGroupId = "";
  let templateId = period?.templateId || "";
  try {
    const detailRes = await runner.runWithRetry((sig) => api.getSurveyDetail(surveyId, sig), `Detail ${surveyName}`);
    const detailData = detailRes?.data || detailRes || {};
    regionGroupId = String(detailData.regionGroupId || "");
    if (!templateId && Array.isArray(detailData.surveyTemplates) && detailData.surveyTemplates.length > 0) {
      const capi = detailData.surveyTemplates.find((t) => String(t.mode || "").toUpperCase() === "CAPI");
      templateId = String((capi || detailData.surveyTemplates[0]).templateId || "");
    }
  } catch (err) {
    if (err?.fatal) throw err;
  }

  let customDataColumns = [];
  if (templateId) {
    try {
      const cdRes = await runner.runWithRetry((sig) => api.getTemplateCustomData(templateId, sig), "Custom data template");
      customDataColumns = normalizeCustomDataColumns(cdRes?.data || cdRes);
    } catch (err) {
      if (err?.fatal) throw err;
    }
  }

  let userInfo = null;
  let myRegionCode = "";
  let smallestAreaOrder = 2;
  try {
    const meRes = await runner.runWithRetry((sig) => api.getUserInfo(periodId, sig), "FASIH myinfo");
    userInfo = meRes?.data || meRes || {};
    const regIds = userInfo.regionId;
    if (Array.isArray(regIds) && regIds.length > 0) {
      myRegionCode = String(regIds[0] || "");
    } else if (Array.isArray(userInfo.allocations) && userInfo.allocations[0]?.parentRegionCode) {
      myRegionCode = String(userInfo.allocations[0].parentRegionCode);
    }
    if (userInfo.surveyRole?.smallestAreaOrder !== undefined && userInfo.surveyRole?.smallestAreaOrder !== null) {
      smallestAreaOrder = Number(userInfo.surveyRole.smallestAreaOrder) || 2;
    }
  } catch (err) {
    if (err?.fatal) throw err;
  }

  let aggregation = [];
  try {
    const aggRes = await runner.runWithRetry(
      (sig) =>
        api.getDatatableAggregation(
          {
            surveyPeriodId: periodId,
            filterTargetType,
            errorStatusType
          },
          sig
        ),
      `Agregasi ${surveyName}`
    );
    aggregation = Array.isArray(aggRes?.searchAggregation) ? aggRes.searchAggregation : [];
    stats.expectedTotal = aggregation.reduce((sum, item) => sum + (Number(item?.docCount) || 0), 0);
  } catch (err) {
    if (err?.fatal) throw err;
  }

  // 2. Resolve region chain if available
  const chain = {};
  if (regionGroupId && myRegionCode) {
    try {
      const regRes = await runner.runWithRetry(
        (sig) => api.getRegionBySmallestCode(regionGroupId, myRegionCode, smallestAreaOrder, sig),
        "Hierarki wilayah FASIH"
      );
      let cur = regRes?.data?.level1 || regRes?.level1;
      let lvl = 1;
      const maxLvl = Math.max(1, Math.min(6, smallestAreaOrder));
      while (cur && typeof cur === "object" && lvl <= maxLvl) {
        chain[lvl] = {
          id: String(cur.id || ""),
          fullCode: String(cur.fullCode || ""),
          code: String(cur.code || ""),
          name: String(cur.name || "")
        };
        lvl += 1;
        cur = cur[`level${lvl}`];
      }
    } catch (err) {
      if (err?.fatal) throw err;
    }
  }

  // 3. Collect records with recursive regional sharding
  const collected = [];
  const seenIds = new Set();
  const addRows = (rows) => {
    for (const row of rows) {
      const aid = String(row?.id || "").trim();
      if (aid && !seenIds.has(aid)) {
        seenIds.add(aid);
        collected.push(row);
      }
    }
  };

  const kabFilter = Array.isArray(filterValues?.kode_kab) ? filterValues.kode_kab.map(String).filter(Boolean) : [];
  const provFilter = Array.isArray(filterValues?.kode_prov) ? filterValues.kode_prov.map(String).filter(Boolean) : [];

  const canTryUnsharded =
    (kabFilter.length === 0 && provFilter.length === 0) ||
    (myRegionCode &&
      (kabFilter.length === 0 || (kabFilter.length === 1 && kabFilter[0] === myRegionCode)) &&
      (provFilter.length === 0 || (provFilter.length === 1 && myRegionCode.startsWith(provFilter[0]))));

  let finishedUnsharded = false;
  if (canTryUnsharded) {
    const first = await paginateDatatableShard({
      api,
      runner,
      surveyPeriodId: periodId,
      extraRegionParams: {},
      pageSize,
      filterTargetType,
      errorStatusType,
      allowTruncatedAtCap: !regionGroupId,
      labelPrefix: surveyName,
      stats,
      onProgress
    });
    if (first.totalHit < 950 || !regionGroupId) {
      addRows(first.rows);
      finishedUnsharded = true;
    }
  }

  if (!finishedUnsharded && regionGroupId && chain[1]?.id) {
    const harvestLevel = async (level, parentFullCode, parentParams) => {
      let children = [];
      if (smallestAreaOrder >= level && chain[level]?.id) {
        children = [chain[level]];
      } else {
        const lvlRes = await runner.runWithRetry(
          (sig) => api.getRegionLevel(level, regionGroupId, parentFullCode, sig),
          `Wilayah level ${level} (${parentFullCode})`
        );
        children = Array.isArray(lvlRes?.data) ? lvlRes.data : [];
      }

      const filteredChildren = children.filter((child) => {
        const code = String(child.code || "");
        if ((level === 3 || level === 4) && code === "000") return false;
        if (level === 5 && code === "0000") return false;
        if (!child.id) return false;
        return passesDesiredRegionFilter(level, child.fullCode, filterValues);
      });

      stats.requestsQueued += filteredChildren.length;
      for (const child of filteredChildren) {
        const childId = String(child.id);
        const childFull = String(child.fullCode || "");
        const childParams = { ...parentParams, [`region${level}Id`]: childId };

        const shard = await paginateDatatableShard({
          api,
          runner,
          surveyPeriodId: periodId,
          extraRegionParams: childParams,
          pageSize,
          filterTargetType,
          errorStatusType,
          allowTruncatedAtCap: level >= 6,
          labelPrefix: `${surveyName} · ${child.name || childFull}`,
          stats,
          onProgress
        });

        if (shard.totalHit === 0) continue;
        if (shard.totalHit < 950 || level >= 6) {
          addRows(shard.rows);
        } else {
          await harvestLevel(level + 1, childFull, childParams);
        }
      }
    };

    if (smallestAreaOrder <= 1) {
      const l1 = chain[1];
      if (passesDesiredRegionFilter(1, l1.fullCode, filterValues)) {
        await harvestLevel(2, l1.fullCode, { region1Id: l1.id });
      }
    } else if (chain[2]?.id) {
      if (passesDesiredRegionFilter(2, chain[2].fullCode, filterValues)) {
        await harvestLevel(3, chain[2].fullCode, { region1Id: chain[1].id, region2Id: chain[2].id });
      }
    } else {
      await harvestLevel(2, chain[1].fullCode, { region1Id: chain[1].id });
    }
  } else if (!finishedUnsharded) {
    const fallback = await paginateDatatableShard({
      api,
      runner,
      surveyPeriodId: periodId,
      extraRegionParams: {},
      pageSize,
      filterTargetType,
      errorStatusType,
      allowTruncatedAtCap: true,
      labelPrefix: surveyName,
      stats,
      onProgress
    });
    const matched = fallback.rows.filter((r) => passesDesiredRegionFilter(6, extractFasihRegion(r).kode_sls, filterValues));
    addRows(matched);
  }

  // 4. Resolve officers & normalize records
  const officerDir = buildOfficerDirectoryFromRecords(collected);
  if (resolveOfficers && collected.length > 0) {
    await resolveMissingOfficers({ api, runner, records: collected, dir: officerDir });
  }

  const normalizedRecords = collected.map((raw) => {
    const reg = extractFasihRegion(raw);
    const enrichedBase = { ...raw, ...reg };
    const off = resolveRowOfficers(enrichedBase, officerDir, allocation);
    const statusRaw = String(raw.assignmentStatusAlias || raw.status || "OPEN").trim();
    const statusBucket = classifyFasihStatus(statusRaw);

    const out = {
      survey_id: surveyId,
      survey_name: surveyName,
      survey_period_id: periodId,
      period_name: periodName,
      id: String(raw.id || ""),
      codeIdentity: String(raw.codeIdentity || ""),
      assignmentStatusAlias: statusRaw,
      status_kategori: FASIH_STATUS_LABELS[statusBucket] || statusBucket,
      status_bucket: statusBucket,
      is_target: raw.isTarget === false ? "Tambahan" : "Target",
      isTarget: raw.isTarget !== false,
      sourceFrom: String(raw.sourceFrom || ""),
      ...reg,
      pml: off.pml,
      pcl: off.pcl,
      pml_email: off.pml_email,
      pcl_email: off.pcl_email,
      currentUserFullname: String(raw.currentUserFullname || raw.currentUserUsername || ""),
      currentUserSurveyRoleName: String(raw.currentUserSurveyRoleName || ""),
      sumError: Number(raw.sumError || 0),
      sumRemark: Number(raw.sumRemark || 0),
      sumClean: Number(raw.sumClean || 0),
      dateModified: String(raw.dateModified || "")
    };

    for (let i = 1; i <= 10; i += 1) {
      const k = `data${i}`;
      out[k] = raw[k] === null || raw[k] === undefined ? "" : String(raw[k]);
    }
    return out;
  });

  normalizedRecords.sort(
    (a, b) =>
      String(a.kode_sls).localeCompare(String(b.kode_sls)) ||
      String(a.codeIdentity).localeCompare(String(b.codeIdentity)) ||
      String(a.id).localeCompare(String(b.id))
  );

  return {
    surveyId,
    surveyName,
    periodId,
    periodName,
    userInfo,
    aggregation,
    expectedTotal: stats.expectedTotal,
    customDataColumns,
    records: normalizedRecords,
    stats
  };
}

/**
 * Aggregate normalized FASIH records across provinsi, kabupaten, kecamatan, desa, and sls levels.
 */
export function aggregateFasihByLevel(records) {
  const byLevel = {
    provinsi: new Map(),
    kabupaten: new Map(),
    kecamatan: new Map(),
    desa: new Map(),
    sls: new Map()
  };

  const bump = (map, code, rec) => {
    if (!code) return;
    if (!map.has(code)) {
      map.set(code, createEmptyFasihCounts());
    }
    const c = map.get(code);
    c.fasih_total += 1;
    const bucketKey = `fasih_${rec.status_bucket || "other"}`;
    if (c[bucketKey] !== undefined) {
      c[bucketKey] += 1;
    } else {
      c.fasih_other += 1;
    }
    if (rec.isTarget) c.fasih_target += 1;
    else c.fasih_tambahan += 1;
  };

  for (const rec of records || []) {
    bump(byLevel.provinsi, rec.kode_prov, rec);
    bump(byLevel.kabupaten, rec.kode_kab, rec);
    bump(byLevel.kecamatan, rec.kode_kec, rec);
    bump(byLevel.desa, rec.kode_desa, rec);
    bump(byLevel.sls, rec.kode_sls, rec);
  }

  return byLevel;
}

/**
 * Crawl one or more selected FASIH survey+period targets and merge records & regional aggregates.
 */
export async function crawlFasihTargets({
  api,
  runner,
  targets,
  filterValues = {},
  filterTargetType = "ALL",
  errorStatusType = -1,
  pageSize = 100,
  resolveOfficers = true,
  allocation = null,
  onProgress = null
}) {
  const perTarget = [];
  const allRecords = [];

  for (const tgt of targets || []) {
    if (!tgt?.survey || !tgt?.period?.id) continue;
    const res = await crawlFasihSurveyPeriod({
      api,
      runner,
      survey: tgt.survey,
      period: tgt.period,
      filterValues,
      filterTargetType,
      errorStatusType,
      pageSize,
      resolveOfficers,
      allocation,
      onProgress
    });
    perTarget.push(res);
    allRecords.push(...res.records);
  }

  allRecords.sort(
    (a, b) =>
      String(a.survey_name).localeCompare(String(b.survey_name)) ||
      String(a.kode_sls).localeCompare(String(b.kode_sls)) ||
      String(a.codeIdentity).localeCompare(String(b.codeIdentity))
  );

  // Merge customDataColumns from first target with labels
  const customDataColumns = perTarget.find((t) => t.customDataColumns.length > 0)?.customDataColumns || [];
  const byLevel = aggregateFasihByLevel(allRecords);

  return {
    fetchedAt: new Date().toISOString(),
    filterTargetType,
    targets: perTarget.map((t) => ({
      surveyId: t.surveyId,
      surveyName: t.surveyName,
      periodId: t.periodId,
      periodName: t.periodName,
      expectedTotal: t.expectedTotal,
      fetchedCount: t.records.length,
      aggregation: t.aggregation
    })),
    userInfo: perTarget.find((t) => t.userInfo)?.userInfo || null,
    customDataColumns,
    records: allRecords,
    byLevel
  };
}

/**
 * Attach aggregated FASIH status counts onto DIP drilldown rows for a given region level.
 */
export function attachFasihCountsToRow(row, fasihLevelMap) {
  const empty = createEmptyFasihCounts();
  if (!fasihLevelMap) return { ...row, ...empty };
  const counts = fasihLevelMap.get(String(row.id_wilayah || "")) || empty;
  return {
    ...row,
    ...counts,
    fasih_open__pct: counts.fasih_total > 0 ? Number(((counts.fasih_open / counts.fasih_total) * 100).toFixed(2)) : 0,
    fasih_draft__pct: counts.fasih_total > 0 ? Number(((counts.fasih_draft / counts.fasih_total) * 100).toFixed(2)) : 0,
    fasih_submit__pct: counts.fasih_total > 0 ? Number(((counts.fasih_submit / counts.fasih_total) * 100).toFixed(2)) : 0,
    fasih_reject__pct: counts.fasih_total > 0 ? Number(((counts.fasih_reject / counts.fasih_total) * 100).toFixed(2)) : 0,
    fasih_completed__pct: counts.fasih_total > 0 ? Number(((counts.fasih_completed / counts.fasih_total) * 100).toFixed(2)) : 0
  };
}

/**
 * Filter FASIH assignment records for the Monitor tab.
 */
export function filterFasihRecords(
  records,
  { search = "", statusFilter = "all", targetFilter = "all", surveyFilter = "", pmlFilter = "", pclFilter = "" } = {}
) {
  const q = String(search || "").trim().toLowerCase();
  return (records || []).filter((r) => {
    if (statusFilter && statusFilter !== "all" && r.status_bucket !== statusFilter) return false;
    if (targetFilter === "target" && !r.isTarget) return false;
    if (targetFilter === "tambahan" && r.isTarget) return false;
    if (surveyFilter && String(r.survey_id || "") !== surveyFilter) return false;
    if (pmlFilter && String(r.pml || "") !== pmlFilter) return false;
    if (pclFilter && String(r.pcl || "") !== pclFilter) return false;

    if (q) {
      const hay = [
        r.survey_name,
        r.kode_sls,
        r.nama_sls,
        r.nama_desa,
        r.nama_kec,
        r.codeIdentity,
        r.data1,
        r.data2,
        r.data8,
        r.assignmentStatusAlias,
        r.pml,
        r.pcl,
        r.currentUserFullname
      ]
        .filter(Boolean)
        .join(" ")
        .toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}
