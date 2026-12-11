const FASIH_ORIGIN = "https://fasih-sm.bps.go.id";
const DATATABLE_COLUMNS = [
  { data: "id", orderable: true },
  { data: "codeIdentity", orderable: true },
  { data: "data1", orderable: true },
  { data: "data2", orderable: true },
  { data: "data3", orderable: true },
  { data: "data4", orderable: true },
  { data: "data5", orderable: true },
  { data: "data6", orderable: true },
  { data: "data7", orderable: true },
  { data: "data8", orderable: true },
  { data: "data9", orderable: true },
  { data: "data10", orderable: true }
];

function createBackgroundTransport() {
  return async (msg) => {
    if (typeof chrome === "undefined" || !chrome.runtime?.sendMessage) {
      throw new Error("Runtime ekstensi Chrome tidak tersedia untuk koneksi FASIH-SM.");
    }
    return new Promise((resolve, reject) => {
      chrome.runtime.sendMessage(msg, (res) => {
        if (chrome.runtime.lastError) {
          reject(new Error(chrome.runtime.lastError.message));
          return;
        }
        resolve(res);
      });
    });
  };
}

/**
 * Client for fasih-sm.bps.go.id communicating via MV3 background service worker
 * (or injected transport/fetchImpl for offline unit tests).
 */
export class FasihApiClient {
  constructor({ baseUrl = FASIH_ORIGIN, transport = null, fetchImpl = null } = {}) {
    this.baseUrl = baseUrl.replace(/\/$/, "");
    this.fetchImpl = fetchImpl;
    this.transport = transport || (fetchImpl ? null : createBackgroundTransport());
  }

  async checkSession() {
    if (this.transport) {
      return this.transport({ type: "FASIH_CHECK_SESSION" });
    }
    const res = await this.requestJson("/app/api/survey/api/v1/users/check-user", {
      method: "POST",
      body: {}
    });
    const userData = res?.data || res || {};
    return {
      active: Boolean(userData?.id || userData?.username || res?.success),
      user: userData
    };
  }

  async openLoginTab() {
    if (this.transport) {
      return this.transport({ type: "FASIH_OPEN_LOGIN" });
    }
    return { ok: false };
  }

  async requestJson(path, { method = "GET", params = null, body = null, signal = null } = {}) {
    if (signal?.aborted) {
      throw new Error("Dibatalkan oleh pengguna");
    }

    if (this.transport) {
      const res = await this.transport({
        type: "FASIH_FETCH",
        path,
        method,
        params,
        body
      });
      if (signal?.aborted) {
        throw new Error("Dibatalkan oleh pengguna");
      }
      if (!res?.ok) {
        const err = new Error(res?.error || `Gagal mengakses FASIH-SM (${res?.status || "network"})`);
        err.status = res?.status || 0;
        err.authRequired = Boolean(res?.authRequired);
        err.wafBlocked = Boolean(res?.wafBlocked);
        err.retryAfterMs = res?.retryAfterMs || null;
        if (err.authRequired || err.wafBlocked || (err.status >= 400 && err.status < 500 && err.status !== 429)) {
          err.fatal = true;
        }
        throw err;
      }
      return res.data;
    }

    const url = new URL(path, this.baseUrl);
    if (params) {
      for (const [k, v] of Object.entries(params)) {
        if (v === undefined || v === null) continue;
        url.searchParams.set(k, String(v));
      }
    }
    const upper = String(method || "GET").toUpperCase();
    const res = await this.fetchImpl(url.toString(), {
      method: upper,
      credentials: "include",
      headers: {
        Accept: "application/json, text/plain, */*",
        ...(body !== null && body !== undefined && upper !== "GET" ? { "Content-Type": "application/json" } : {})
      },
      body: body !== null && body !== undefined && upper !== "GET" ? JSON.stringify(body) : undefined,
      signal
    });
    if (res.status === 401 || res.status === 403) {
      const err = new Error(`Sesi FASIH-SM ditolak / kedaluwarsa (HTTP ${res.status}).`);
      err.status = res.status;
      err.authRequired = res.status === 401;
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

  getUserInfo(surveyPeriodId = null, signal = null) {
    return this.requestJson("/app/api/survey/api/v1/users/myinfo", {
      method: "GET",
      params: surveyPeriodId ? { surveyPeriodId } : null,
      signal
    });
  }

  getSurveysDatatable({ pageNumber = 0, pageSize = 50, keywordSearch = "", surveyType = "" } = {}, signal = null) {
    return this.requestJson("/app/api/survey/api/v1/surveys/datatable", {
      method: "POST",
      params: { surveyType },
      body: {
        pageNumber,
        pageSize,
        keywordSearch,
        sortBy: "CREATED_AT",
        sortDirection: "DESC"
      },
      signal
    });
  }

  getSurveyPeriodsMy(surveyId, signal = null) {
    return this.requestJson("/app/api/survey/api/v1/survey-periods/my", {
      method: "GET",
      params: { surveyId },
      signal
    });
  }

  getSurveyDetail(surveyId, signal = null) {
    return this.requestJson(`/app/api/survey/api/v1/surveys/${encodeURIComponent(surveyId)}`, {
      method: "GET",
      signal
    });
  }

  getTemplateCustomData(templateId, signal = null) {
    return this.requestJson(`/app/api/assignment-sync/api/mobile/template/custom-data/${encodeURIComponent(templateId)}`, {
      method: "GET",
      signal
    });
  }

  getRegionBySmallestCode(groupId, smallestLevelFullCode, level, signal = null) {
    return this.requestJson("/app/api/region/api/v1/region/custom-by-smallest-code-and-level", {
      method: "GET",
      params: { groupId, smallestLevelFullCode, level },
      signal
    });
  }

  getRegionLevel(level, groupId, parentFullCode, signal = null) {
    const parentParamKey = `level${level - 1}FullCode`;
    return this.requestJson(`/app/api/region/api/v1/region/level${level}`, {
      method: "GET",
      params: {
        groupId,
        [parentParamKey]: parentFullCode
      },
      signal
    });
  }

  getDatatableAggregation(
    { surveyPeriodId, filterTargetType = "ALL", errorStatusType = -1, extraRegionParams = {}, search = "" },
    signal = null
  ) {
    return this.requestJson("/app/api/analytic/api/v2/assignment/datatable-all-user-survey-periode-aggregation", {
      method: "POST",
      body: {
        search: { value: String(search || ""), regex: false },
        assignmentExtraParam: {
          surveyPeriodId,
          assignmentErrorStatusType: errorStatusType,
          filterTargetType,
          ...extraRegionParams
        }
      },
      signal
    });
  }

  queryDatatableAssignments(
    {
      surveyPeriodId,
      start = 0,
      length = 100,
      filterTargetType = "ALL",
      errorStatusType = -1,
      extraRegionParams = {},
      search = ""
    },
    signal = null
  ) {
    return this.requestJson("/app/api/analytic/api/v2/assignment/datatable-all-user-survey-periode", {
      method: "POST",
      body: {
        start,
        length,
        columns: DATATABLE_COLUMNS,
        order: [],
        search: { value: String(search || ""), regex: false },
        assignmentExtraParam: {
          surveyPeriodId,
          assignmentErrorStatusType: errorStatusType,
          filterTargetType,
          ...extraRegionParams
        }
      },
      signal
    });
  }

  getStructureApproval(assignmentId, signal = null) {
    return this.requestJson("/app/api/assignment-general/api/assignment-responsibility/get-structure-approval", {
      method: "GET",
      params: { assignmentId },
      signal
    });
  }
}
